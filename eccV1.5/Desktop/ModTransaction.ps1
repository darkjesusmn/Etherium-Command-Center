# Worker-only. Load LocalGuards and ModStaging first. The host owns the
# profile-change lease. Neither a browser plan nor a provider chooses a root.
. "$PSScriptRoot\ModHistory.ps1"
function Get-EccModHash([string]$File){
    $reader=[IO.File]::OpenRead((LocalPath $File))
    $hash=[Security.Cryptography.SHA256]::Create()
    try{
        [Ecc.ModStageIO]::EnsureRegular($reader)
        [BitConverter]::ToString($hash.ComputeHash($reader)).Replace('-','')
    }finally{$reader.Dispose();$hash.Dispose()}
}

function Test-EccActiveMinecraftPack([string]$Kind,[string]$PackId){
    return $Kind -eq 'MinecraftPack' -and $PackId -cmatch '\Aactive-[1-9][0-9]{0,18}\z'
}

function Get-EccModTarget([string]$EccRoot,[string]$GameRoot,[string]$Kind,[string]$PackId){
    $base=(LocalPath $EccRoot).TrimEnd('\')
    $game=(LocalPath $GameRoot).TrimEnd('\')
    if($base.Length -lt 4 -or $game.Length -lt 4 -or ![IO.Directory]::Exists($base) -or ![IO.Directory]::Exists($game) -or
       $game -eq $base -or ($game.StartsWith("$base\",[StringComparison]::OrdinalIgnoreCase) -and
       $game.Substring($base.Length+1) -notmatch '^(Servers|Games)\\[^\\]+')){
        Refuse 'Choose a dedicated local game installation outside ECC application files.'
    }
    if((Test-EccActiveMinecraftPack $Kind $PackId) -or ($Kind -eq 'HytalePack' -and $PackId -cmatch '\Aactive-[1-9][0-9]{0,18}\z')){
        if(("$base\").StartsWith("$game\",[StringComparison]::OrdinalIgnoreCase)){Refuse 'ECC cannot be located inside the destination.'}
        return $game
    }
    if($Kind -in 'MinecraftPack','HytalePack'){
        if($PackId -notmatch '\A[1-9][0-9]{0,18}\z'){Refuse 'Select a verified server pack project.'}
    }elseif($PackId){Refuse 'Only server packs use a project folder.'}
    $leaf=switch($Kind){
        MinecraftPack {"ECC-ServerPacks\$PackId"}
        HytalePack {"ECC-ServerPacks\$PackId"}
        Minecraft {'mods'}
        Hytale {'mods'}
        ProjectZomboid {'mods'}
        SptServer {'user\mods'}
        SptClient {'BepInEx\plugins'}
        default {Refuse 'Unsupported mod destination.'}
    }
    $folder=LocalPath "$game\$leaf"
    if(("$base\").StartsWith("$folder\",[StringComparison]::OrdinalIgnoreCase)){
        Refuse 'ECC cannot be located inside the destination.'
    }
    $folder
}

function Assert-EccModLease([scriptblock]$CanApply){
    $allowed=if($CanApply){& $CanApply}
    if($allowed -isnot [bool] -or !$allowed){Refuse 'Stop the server and refresh the saved profile before changing mods.'}
}

function Assert-EccModFile([string]$Kind,[string]$Path,[switch]$ManagedJar,[switch]$ActivePack){
    $relative=Resolve-EccModRelativePath $Path
    if($ActivePack -and $Kind -eq 'HytalePack'){
        if($relative -notmatch '\Amods\\[^\\]+\.(jar|zip)\z' -or $relative -match '[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]'){
            Refuse 'Only JAR and ZIP files directly in the Hytale pack mods folder can be updated.'
        }
    }elseif($ActivePack){
        if($Kind -ne 'MinecraftPack' -or
           $relative -notmatch '\A(ECC-Pack\.json|mods\\[^\\]+\.jar|(config|defaultconfigs|kubejs|scripts|resourcepacks|global_packs|patchouli_books)\\.+)\z' -or
           $relative -match 'password|passwd|credential|token|secret|api[-_]?key|private[-_]?key|authorization|bearer|(^|\\)\.env(\.|\\|\z)' -or
           $relative -match '\.(exe|dll|bat|cmd|com|msi|msp|scr|pif|ps1|psm1|psd1|vbs|vbe|jse|wsf|wsh|hta|sys|reg|cpl|sh|key|pem|pfx|p12|jks|kdbx)\z' -or
           ($relative -match '\.jar\z' -and $relative -notmatch '^mods\\') -or
           ($relative -match '\.js\z' -and $relative -notmatch '^kubejs\\')){
            Refuse 'Unsupported or sensitive active Minecraft pack path.'
        }
    }
    if(($Kind -eq 'Minecraft' -and $relative -notmatch '^[^\\]+\.jar\z' -and
        !($ManagedJar -and $relative -match '^[^\\]+\.jar\.disabled\z')) -or
       ($Kind -eq 'Hytale' -and $relative -notmatch '^[^\\]+\.(jar|zip)\z') -or
       ($Kind -in 'SptServer','ProjectZomboid' -and $relative -notmatch '^[^\\]+\\') -or
       ($Kind -eq 'SptServer' -and $relative -match '^(user|BepInEx|SPT|SPT_Runtime)\\')){
        Refuse 'Mod file does not match the selected game destination.'
    }
    $relative
}

function Write-EccModEvent($Trace,$Level,$Message,$Elapsed=0){
    try{if($Trace){$null=& $Trace $Level $Message $Elapsed}else{Write-Verbose "$Level $Message"}}catch{}
}

# Stage beside the destination before publishing. Move never overwrites a new
# file. Replace retains the displaced original until its hash is checked.
function Set-EccModFile($SourceFile,$TargetFile,$Before,$After,$Journal,$Row){
    $parent=[IO.Path]::GetDirectoryName((LocalPath $TargetFile))
    $null=[IO.Directory]::CreateDirectory($parent)
    $temp=LocalPath "$parent\.ecc-$([guid]::NewGuid().ToString('N')).tmp"
    $owned=$false
    try{
        [IO.File]::Copy((LocalPath $SourceFile),$temp,$false)
        $owned=$true
        if((Get-EccModHash $temp) -ne $After){Refuse 'Mod contents changed during the copy.'}
        if($Before){
            if((Get-EccModHash $TargetFile) -ne $Before){Refuse 'A mod changed after review. Refresh and try again.'}
            $previous="$temp.old"
            [IO.File]::Replace($temp,$TargetFile,$previous)
            $owned=$false
            if($null -ne $Journal){$Journal.Add($Row)}
            if((Get-EccModHash $previous) -ne $Before){
                [IO.File]::Replace($previous,$TargetFile,$temp)
                $owned=$true
                Refuse 'A concurrent mod edit was preserved. Review the changes.'
            }
            [IO.File]::Delete($previous)
        }else{
            [IO.File]::Move($temp,$TargetFile)
            $owned=$false
            if($null -ne $Journal){$Journal.Add($Row)}
        }
    }finally{if($owned){[IO.File]::Delete((LocalPath $temp))}}
}

function Remove-EccVerifiedModFile($Target,$ExpectedHash,$Journal,$Row){
    if((Get-EccModHash $Target) -ne $ExpectedHash){Refuse 'Mod changed during removal.'}
    $parent=[IO.Path]::GetDirectoryName((LocalPath $Target))
    $deferred=LocalPath "$parent\.ecc-$([guid]::NewGuid().ToString('N')).old"
    [IO.File]::Move((LocalPath $Target),$deferred)
    try{
        if((Get-EccModHash $deferred) -ne $ExpectedHash){Refuse 'A concurrent mod edit was preserved. Review the changes.'}
        [IO.File]::Delete($deferred)
    }catch{
        [IO.File]::Move($deferred,(LocalPath $Target))
        throw
    }
    if($null -ne $Journal){$Journal.Add($Row)}
}

function Undo-EccModFiles($Destination,$Backup,$Entries,$Kind,[switch]$RequireInstalled,[scriptblock]$CanApply,[scriptblock]$BeforeUndo,[switch]$ManagedJar,[switch]$ActivePack){
    # Preflight the entire restore. Never remove a user's subsequent edits.
    $pending=[Collections.Generic.Stack[object]]::new()
    $seen=@{}
    foreach($item in $Entries){
        $rel=Assert-EccModFile $Kind $item.Path -ManagedJar:$ManagedJar -ActivePack:$ActivePack
        if($seen.ContainsKey($rel) -or (!$item.After -and (!$item.Before -or (!$ActivePack -and $Kind -notin 'Minecraft','Hytale'))) -or
           ($item.After -and $item.After -notmatch '\A[a-f0-9]{64}\z') -or
           ($item.Before -and ((!$ActivePack -and !$ManagedJar -and (Test-EccModConfig $rel)) -or $item.Before -notmatch '\A[a-f0-9]{64}\z'))){Refuse 'Invalid mod recovery record.'}
        $seen[$rel]=$true
        $target=LocalPath "$Destination\$rel"
        if([IO.Directory]::Exists($target)){Refuse 'A folder conflicts with the mod restore.'}
        $current=if([IO.File]::Exists($target)){Get-EccModHash $target}else{''}
        if(!$RequireInstalled -and $current -eq [string]$item.Before){continue}
        if($current -ne $item.After){Refuse 'A mod changed after installation. Resolve the edit before restoring.'}
        if($item.Before -and (Get-EccModHash "$Backup\files\$rel") -ne $item.Before){Refuse 'Backup verification failed. Restore stopped.'}
        $pending.Push($item)
    }
    if($CanApply){Assert-EccModLease $CanApply}
    if($BeforeUndo){$null=& $BeforeUndo}
    while($pending.Count){
        if($CanApply -and $pending.Count%64 -eq 0){Assert-EccModLease $CanApply}
        $item=$pending.Pop()
        $target=LocalPath "$Destination\$($item.Path)"
        if($item.Before){Set-EccModFile "$Backup\files\$($item.Path)" $target $item.After $item.Before}
        else{Remove-EccVerifiedModFile $target $item.After}
    }
    if(!$ActivePack -and $Kind -in 'SptServer','SptClient','MinecraftPack','HytalePack'){
        # Only these previously absent subdirectories belong to the install.
        $created=@{}
        foreach($rel in $seen.Keys){
            $dir=[IO.Path]::GetDirectoryName($rel)
            while($dir){$created[$dir]=$true;$dir=[IO.Path]::GetDirectoryName($dir)}
        }
        foreach($rel in ($created.Keys|Sort-Object Length -Descending)){
            $dir=LocalPath "$Destination\$rel"
            if([IO.Directory]::Exists($dir) -and ![IO.Directory]::GetFileSystemEntries($dir).Length){
                [IO.Directory]::Delete($dir,$false)
            }
        }
        if($Kind -in 'MinecraftPack','HytalePack' -and [IO.Directory]::Exists($Destination) -and
           ![IO.Directory]::GetFileSystemEntries($Destination).Length){[IO.Directory]::Delete((LocalPath $Destination),$false)}
    }
}

function Assert-EccModFolder($SourceFolder,$Rows){
    $expected=@{}
    $directories=@{}
    foreach($item in $Rows){
        $expected[$item.Path]=$item.After
        $dir=[IO.Path]::GetDirectoryName($item.Path)
        while($dir){$directories[$dir]=$true;$dir=[IO.Path]::GetDirectoryName($dir)}
    }
    $pending=[Collections.Generic.Stack[string]]::new()
    $pending.Push($SourceFolder)
    while($pending.Count){
        $path=LocalPath $pending.Pop()
        foreach($child in [IO.DirectoryInfo]::new($path).EnumerateFileSystemInfos()){
            $rel=$child.FullName.Substring($SourceFolder.Length+1)
            if($child.Attributes -band [IO.FileAttributes]::ReparsePoint){Refuse 'Unexpected link in the staged mod.'}
            if($child -is [IO.DirectoryInfo] -and $directories.ContainsKey($rel)){$pending.Push($child.FullName)}
            elseif($expected.ContainsKey($rel) -and (Get-EccModHash $child.FullName) -eq $expected[$rel]){$expected.Remove($rel)}
            else{Refuse 'Mod staging contents changed before installation.'}
        }
    }
    if($expected.Count){Refuse 'Incomplete staged mod. Installation stopped.'}
}

function Invoke-EccModTransaction {
    param([string]$EccRoot,[string]$GameRoot,[string]$Kind,[string]$Prefix,[string]$Revision,
          [object[]]$Stage,[hashtable]$Expected=@{},[scriptblock]$CanApply,[scriptblock]$Cancelled,
          [scriptblock]$Progress,[scriptblock]$Trace,[long]$AvailableBytes=[long]::MaxValue,
          [string]$RestoreId,[string]$ReceiptHash,[string]$PackId,[hashtable]$RemoveExpected=@{},
          $ManagePackage,[string]$ManageAction,[string]$HytalePackReceipt,[switch]$AdoptHytalePack)
    $watch=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    $lease=$scratch=$null
    $prepared=$false
    $manage=$PSBoundParameters.ContainsKey('ManagePackage') -or $PSBoundParameters.ContainsKey('ManageAction')
    $applied=[Collections.Generic.List[object]]::new()
    $span=if($RestoreId){'Restore-EccModTransaction'}else{'Invoke-EccModTransaction'}
    try{
        Write-EccModEvent $Trace DEBUG 'Checking profile lock, destination and mod files.'
        Assert-EccModLease $CanApply
        if($manage -and (!$ManagePackage -or $ManageAction -cnotin 'Enable','Disable','Uninstall' -or $Kind -ne 'Minecraft' -or
           $Stage.Count -or $RestoreId -or $ReceiptHash -or $PackId -or $Expected.Count -or $RemoveExpected.Count)){
            Refuse 'Choose one managed Minecraft JAR and a supported action.'
        }
        $store=Get-EccModStore $EccRoot $Prefix $Revision
        $scope=Get-EccModScope $EccRoot $GameRoot
        $null=[IO.Directory]::CreateDirectory($store)
        $lease=[IO.File]::Open((LocalPath "$store\.lock"),'OpenOrCreate','ReadWrite','None')
        [Ecc.ModStageIO]::EnsureRegular($lease)
        $history=Read-EccModIndex $store
        $selected=$latestPack=$null
        foreach($prior in $history.Rows){
            if($prior.Status -eq 'Interrupted' -and $prior.Id -cne $RestoreId){Refuse 'An interrupted mod operation needs recovery before further changes.'}
            if($RestoreId -and $prior.Id -ceq $RestoreId){$selected=$prior}
            if(($HytalePackReceipt -or $AdoptHytalePack) -and $prior.Scope -eq $scope -and $prior.Kind -eq 'HytalePack' -and
               $prior.Status -eq 'Installed' -and ($prior.PackId -ceq $PackId -or ($PackId -like 'active-*' -and $prior.PackId -like 'active-*'))){$latestPack=$prior}
        }
        $pack=$Kind -in 'MinecraftPack','HytalePack'
        if($RestoreId){
            if($Stage -or $RemoveExpected.Count -or $Expected.Count -or $RestoreId -cnotmatch '\A[a-f0-9]{32}\z' -or
               !$selected -or $selected.Status -notin 'Installed','Interrupted' -or $selected.Scope -ne $scope -or
               $selected.Kind -ne $Kind -or ($PackId -and $PackId -cne $selected.PackId)){Refuse 'Invalid mod recovery selection.'}
            $PackId=$selected.PackId
            $dest=Get-EccModTarget $EccRoot $GameRoot $Kind $PackId
            $backup=LocalPath "$store\$RestoreId"
            $receipt=LocalPath "$backup\receipt.json"
            $data=Read-EccModBytes $receipt 16MB
            $hash=[Security.Cryptography.SHA256]::Create()
            try{$digest=[BitConverter]::ToString($hash.ComputeHash($data)).Replace('-','')}finally{$hash.Dispose()}
            if($digest -ne $selected.ReceiptHash -or ($ReceiptHash -and $ReceiptHash -ne $digest)){Refuse 'Mod recovery record changed.'}
            $record=ConvertFrom-Json -InputObject ([Text.Encoding]::UTF8.GetString($data))
            if($record.Id -cne $RestoreId -or $record.Prefix -ne $Prefix -or $record.Kind -ne $Kind -or
               $record.Scope -ne $scope -or $record.PackId -cne $PackId -or $record.Revision -ne $selected.Revision -or
               $record.Files.Count -ne $selected.Files -or !$record.Files.Count){Refuse 'This backup belongs to a different profile or revision.'}
            $managedUndo=$Kind -eq 'Minecraft' -and $record.ManageAction -cin 'Enable','Disable','Uninstall'
            if($managedUndo -and $selected.Status -eq 'Installed'){
                $current=Get-EccMinecraftPackageIndex $history $scope
                $pkg=$record.Packages[0]
                if($current[$pkg.ProjectId].Id -cne $RestoreId){Refuse 'Restore the newer Minecraft change first.'}
                $restoreActive=$record.Files[-1].Path -match '\.jar\z'
                if($record.ManageAction -eq 'Uninstall'){
                    $name=Assert-EccModFile Minecraft $pkg.Path
                    $opposite=if($restoreActive){"$name.disabled"}else{$name}
                    $other=LocalPath "$dest\$opposite"
                    if([IO.File]::Exists($other) -or [IO.Directory]::Exists($other)){Refuse 'The other Minecraft mod path is occupied.'}
                }
                Assert-EccMinecraftDependencies $current $pkg $dest $restoreActive
            }
            Assert-EccModLease $CanApply
            $startUndo={
                $selected.Status='Interrupted'
                Save-EccModIndex $history
            }
            $updateUndo=(Test-EccActiveMinecraftPack $Kind $PackId) -or ($Kind -eq 'HytalePack' -and ($record.HytalePackReceipt -or $record.AdoptHytalePack))
            Undo-EccModFiles $dest $backup $record.Files $Kind -RequireInstalled:($selected.Status -eq 'Installed') -CanApply $CanApply -BeforeUndo $startUndo -ManagedJar:$managedUndo -ActivePack:$updateUndo
            $selected.Status='Restored'
            Save-EccModIndex $history
            Write-EccModEvent $Trace CONTEXT 'Restored verified mod files. Restart the game to load them.'
            $failed=$false
            return
        }
        $dest=Get-EccModTarget $EccRoot $GameRoot $Kind $PackId
        $activePack=Test-EccActiveMinecraftPack $Kind $PackId
        # A separate pack owns a new folder. An active pack owns only reviewed files.
        if($HytalePackReceipt -or $AdoptHytalePack){
            if($Kind -ne 'HytalePack' -or $Stage.Count -ne 1 -or $Stage[0].ProjectId -cne ($PackId -creplace '^active-','') -or
               ($AdoptHytalePack -and ($latestPack -or $HytalePackReceipt)) -or
               (!$AdoptHytalePack -and $latestPack.Id -cne $HytalePackReceipt) -or ![IO.Directory]::Exists($dest)){
                Refuse 'The Hytale server pack changed. Review the update again.'
            }
            if($HytalePackReceipt){
                $managed=Get-EccHytalePackMods $store $latestPack $PackId $scope
                if(($Expected.Count+$RemoveExpected.Count) -ne $managed.Count){Refuse 'Incomplete Hytale pack review.'}
                foreach($path in $managed.Keys){
                    if($Expected[$path] -ne $managed[$path] -and $RemoveExpected[$path] -ne $managed[$path]){
                        Refuse 'Unverified Hytale pack replacement.'
                    }
                }
            }
            $activePack=$true
            $pack=$false
        }elseif($activePack){
            $pack=$false
            if($Stage.Count -ne 1 -or "active-$($Stage[0].ProjectId)" -cne $PackId){Refuse 'Active pack project mismatch.'}
        }
        if($pack -and ($Stage.Count -ne 1 -or [IO.Directory]::Exists($dest) -or [IO.File]::Exists($dest))){
            Refuse 'Choose one server pack and a new project folder. Existing files will not be changed.'
        }
        $id=[guid]::NewGuid().ToString('N')
        $backup=LocalPath "$store\$id"
        $rows=[Collections.Generic.List[object]]::new()
        $sources=@{}
        $needed=0L
        $originals=0L
        $kept=0
        $folder=$null
        $packages=[Collections.Generic.List[object]]::new()
        if($manage){
            $current=Get-EccMinecraftPackageIndex $history $scope
            $change=Resolve-EccMinecraftChange $current $ManagePackage $ManageAction $dest
            $packages.Add($change.Record)
            $originals=[IO.FileInfo]::new("$dest\$($change.From)").Length+4096
            if($ManageAction -ne 'Uninstall'){
                $rows.Add(@{Path=$change.To;Before='';After=$change.Record.Sha256})
            }
            $rows.Add(@{Path=$change.From;Before=$change.Record.Sha256;After=''})
        }
        foreach($package in $Stage){
            $from=Resolve-EccModStageRoot $EccRoot $package.StageRoot
            $metadata=Get-EccModPackageRecord $package $Kind
            if($metadata){
                if($pack -and $metadata.ProjectId -cne $PackId){Refuse 'Server pack project mismatch.'}
                $packages.Add($metadata)
            }
            foreach($file in $package.Files){
                if($Cancelled -and (& $Cancelled)){throw [OperationCanceledException]::new()}
                $name=Resolve-EccModRelativePath $file.RelativePath
                $rel=if($file.TargetPath){
                    if($Kind -notin 'SptServer','SptClient'){Refuse 'Only verified SPT layouts support target remapping.'}
                    Resolve-EccModRelativePath $file.TargetPath
                }elseif($Kind -eq 'SptServer'){$name -replace '^user\\mods\\',''}else{$name}
                $rel=Assert-EccModFile $Kind $rel -ActivePack:$activePack
                if($sources.ContainsKey($rel) -or $sources.Count -ge 10000){Refuse 'Duplicate mod target or too many files.'}
                $sourceFile=LocalPath "$from\$name"
                $sources[$rel]=$sourceFile
                $target=LocalPath "$dest\$rel"
                if([IO.Directory]::Exists($target)){Refuse 'A folder blocks this mod file.'}
                if(($activePack -and $Kind -eq 'HytalePack' -and ([IO.File]::Exists((LocalPath "$dest\mods_disabled\$([IO.Path]::GetFileName($rel))")) -or [IO.File]::Exists((LocalPath "$target.disabled")))) -or
                   ($Kind -eq 'Hytale' -and [IO.File]::Exists((LocalPath "$GameRoot\mods_disabled\$rel"))) -or
                   ($Kind -eq 'Minecraft' -and [IO.File]::Exists((LocalPath "$target.disabled")))){
                    Refuse 'A disabled copy appeared during installation. Refresh the inventory.'
                }
                if($Kind -eq 'SptClient' -and !$rel.Contains('\')){
                    if($rel -notmatch '\.dll\z' -or $sources.Count -ne 1){Refuse 'Choose one standalone SPT client DLL.'}
                }elseif($Kind -in 'SptServer','SptClient'){
                    $first=$rel.Split('\')[0]
                    if(!$folder -and $sources.Count -eq 1){$folder=$first}
                    if($first -cne $folder){Refuse 'Choose a single SPT mod folder.'}
                }
                $before=''
                if([IO.File]::Exists($target)){
                    if($Kind -in 'SptClient','SptServer' -or $pack){Refuse 'Existing mods will not be overwritten.'}
                    if(!$activePack -and (Test-EccModConfig $rel)){$kept++;continue}
                    $before=Get-EccModHash $target
                    if($before -ne $Expected[$rel]){Refuse 'Existing mod is unmanaged or changed. No overwrite allowed.'}
                    $originals+=[IO.FileInfo]::new($target).Length+4096
                }elseif($Expected.ContainsKey($rel)){Refuse 'A managed mod file disappeared. Refresh the inventory.'}
                if([IO.FileInfo]::new($sourceFile).Length -ne $file.Bytes -or (Get-EccModHash $sourceFile) -ne $file.Sha256){Refuse 'Staged mod verification failed.'}
                $needed+=$file.Bytes+4096
                $rows.Add(@{Path=$rel;Before=$before;After=$file.Sha256})
            }
        }
        if(!$rows.Count){Refuse 'No mod changes to install.'}
        if($activePack){
            foreach($path in $Expected.Keys){
                if(!$sources.ContainsKey($path)){Refuse 'Expected pack file missing from the reviewed stage.'}
            }
        }
        foreach($old in $RemoveExpected.Keys){
            $rel=Assert-EccModFile $Kind $old -ActivePack:$activePack
            if((!$activePack -and $Kind -notin 'Minecraft','Hytale') -or $sources.ContainsKey($rel) -or $rows.Count -ge 10000 -or
               $RemoveExpected[$old] -notmatch '\A[a-f0-9]{64}\z'){Refuse 'Invalid managed mod replacement.'}
            $target=LocalPath "$dest\$rel"
            if(![IO.File]::Exists($target) -or (Get-EccModHash $target) -ne $RemoveExpected[$old]){Refuse 'The managed mod changed before replacement.'}
            $sources[$rel]=$null
            $originals+=[IO.FileInfo]::new($target).Length+4096
            $rows.Add(@{Path=$rel;Before=$RemoveExpected[$old];After=''})
        }
        # Re-read under the transaction lock after the download. Review may
        # have preceded local adoption, disabling, removal or recovery.
        $claims=Get-EccLocalModClaims $EccRoot $GameRoot $Kind $PackId
        foreach($item in $rows){
            Assert-EccModDestination $claims $dest $item.Path
            $parent=[IO.Path]::GetDirectoryName($item.Path)
            while($parent){
                if($sources.ContainsKey($parent) -or [IO.File]::Exists("$dest\$parent")){Refuse 'A mod file conflicts with a folder.'}
                $parent=[IO.Path]::GetDirectoryName($parent)
            }
        }
        $disabled=$null
        if($Kind -in 'SptServer','SptClient'){
            $leaf=if($folder){$folder}else{$rows[0].Path}
            if($Kind -eq 'SptServer'){
                if(!($sources.Keys -match '\\(package\.json|[^\\]+\.dll)\z')){Refuse 'No SPT server mod DLL or package.json found.'}
                $disabled=LocalPath "$GameRoot\user\ECC-disabled-mods\$leaf"
            }else{
                if(!($sources.Keys -match '\.dll\z')){Refuse 'No SPT client DLL found.'}
                $disabled=LocalPath "$GameRoot\BepInEx\ECC-disabled-plugins\$leaf"
            }
            if([IO.Directory]::Exists($disabled) -or [IO.File]::Exists($disabled) -or [IO.Directory]::Exists("$dest\$leaf")){
                Refuse 'This SPT folder already exists. Existing mods will not be overwritten.'
            }
        }
        $originals+=8192+1024*$rows.Count
        if($needed+$originals -gt $AvailableBytes -or $originals -gt [IO.DriveInfo]::new($store.Substring(0,1)).AvailableFreeSpace -or
           $needed -gt [IO.DriveInfo]::new($dest.Substring(0,1)).AvailableFreeSpace -or
           ($dest[0] -eq $store[0] -and $needed+$originals -gt [IO.DriveInfo]::new($dest.Substring(0,1)).AvailableFreeSpace)){
            Refuse 'Insufficient space for mod files and verified backups.'
        }
        [Ecc.ModStageIO]::Reserve($backup)
        foreach($item in $rows){
            if($item.Before){
                $saved=LocalPath "$backup\files\$($item.Path)"
                $null=[IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($saved))
                [IO.File]::Copy((LocalPath "$dest\$($item.Path)"),$saved,$false)
                if((Get-EccModHash $saved) -ne $item.Before){Refuse 'Backup verification failed before installation.'}
            }
        }
        $receipt=LocalPath "$backup\receipt.json"
        $record=@{Id=$id;Kind=$Kind;Prefix=$Prefix;Revision=$Revision;Files=$rows.ToArray();Scope=$scope;PackId=$PackId;Packages=$packages.ToArray()}
        if($HytalePackReceipt){$record.HytalePackReceipt=$HytalePackReceipt}
        if($AdoptHytalePack){$record.AdoptHytalePack=$true}
        if($manage){$record.ManageAction=$ManageAction}
        $data=[Text.Encoding]::UTF8.GetBytes(($record|ConvertTo-Json -Depth 8 -Compress))
        if($data.Length -gt 16MB){Refuse 'Too many changes for a single mod receipt.'}
        Write-EccModBytes $receipt $data
        $hash=[Security.Cryptography.SHA256]::Create()
        try{$digest=[BitConverter]::ToString($hash.ComputeHash($data)).Replace('-','')}finally{$hash.Dispose()}
        if((Get-EccModHash $receipt) -ne $digest){Refuse 'Mod recovery record changed.'}
        Assert-EccModLease $CanApply
        $entry=@{Id=$id;ReceiptHash=$digest;Kind=$Kind;Revision=$Revision;Scope=$scope;PackId=$PackId
            CreatedUtc=[DateTime]::UtcNow.ToString('o');Files=$rows.Count;Status='Interrupted';Packages=$packages.ToArray()}
        $history.Rows.Add($entry)
        Save-EccModIndex $history
        $prepared=$true
        $publish=$dest
        if($folder -or $pack){
            # Publish complete SPT folders and server packs by one local rename.
            $container=[IO.Path]::GetDirectoryName($dest)
            if($pack){$null=[IO.Directory]::CreateDirectory($container)}
            else{$null=[IO.Directory]::CreateDirectory($dest)}
            $publish=LocalPath "$container\.ecc-stage-$id"
            [Ecc.ModStageIO]::Reserve($publish)
            $scratch=$publish
        }
        $count=0
        $checkedNew=$false
        if($manage){
            if($Cancelled -and (& $Cancelled)){throw [OperationCanceledException]::new()}
            Assert-EccModLease $CanApply
            $change=Resolve-EccMinecraftChange $current $ManagePackage $ManageAction $dest
            $source=LocalPath "$dest\$($change.From)"
            if($ManageAction -eq 'Uninstall'){
                Remove-EccVerifiedModFile $source $change.Record.Sha256 $applied $rows[0]
            }else{
                # File.Move never overwrites. Both sides of this single rename
                # are journaled so an interrupted restore is also resumable.
                $target=LocalPath "$dest\$($change.To)"
                [IO.File]::Move($source,$target)
                $applied.AddRange($rows)
                if((Get-EccModHash $target) -ne $change.Record.Sha256){Refuse 'The Minecraft JAR changed during the rename.'}
            }
            $count=1
            if($Progress){$null=& $Progress 1 1}
        }else{foreach($item in $rows){
            if($Cancelled -and (& $Cancelled)){throw [OperationCanceledException]::new()}
            if($folder -or $pack){Set-EccModFile $sources[$item.Path] "$publish\$($item.Path)" $item.Before $item.After}
            elseif(!$item.After){
                Assert-EccModLease $CanApply
                if(!$checkedNew){
                    foreach($new in $rows){
                        if($new.After -and (Get-EccModHash "$dest\$($new.Path)") -ne $new.After){Refuse 'Updated mod changed before replacement.'}
                    }
                    $checkedNew=$true
                }
                Remove-EccVerifiedModFile "$dest\$($item.Path)" $item.Before $applied $item
            }else{
                if($count%16 -eq 0){Assert-EccModLease $CanApply}
                if($disabled -and ([IO.Directory]::Exists((LocalPath $disabled)) -or [IO.File]::Exists($disabled))){Refuse 'A disabled plugin appeared during installation.'}
                Set-EccModFile $sources[$item.Path] "$publish\$($item.Path)" $item.Before $item.After $applied $item
            }
            $count++
            if($Progress){$null=& $Progress $count $rows.Count}
        }}
        if($Cancelled -and (& $Cancelled)){throw [OperationCanceledException]::new()}
        if($folder -or $pack){
            Assert-EccModFolder $publish $rows
            if($Cancelled -and (& $Cancelled)){throw [OperationCanceledException]::new()}
            Assert-EccModLease $CanApply
            if($folder){
                if([IO.Directory]::Exists((LocalPath $disabled)) -or [IO.File]::Exists($disabled)){Refuse 'A disabled version appeared during installation.'}
                [IO.Directory]::Move((LocalPath "$publish\$folder"),(LocalPath "$dest\$folder"))
            }else{
                [IO.Directory]::Move((LocalPath $publish),(LocalPath $dest))
                $scratch=$null
            }
            $applied.AddRange($rows)
        }
        # A short batch can lose its lease after the last periodic check.
        Assert-EccModLease $CanApply
        $entry.Status='Installed'
        Save-EccModIndex $history
        $prepared=$false
        $failed=$false
        if($manage){Write-EccModEvent $Trace CONTEXT "Minecraft mod state changed to $($change.Record.State). Restart required."}
        else{Write-EccModEvent $Trace CONTEXT "Installed $count verified files. Preserved $kept settings files. Restart required."}
        [pscustomobject]@{Id=$id;ReceiptHash=$digest;Files=$count;ConfigsPreserved=$kept;RestartRequired=$true;Folder=$folder;PackId=$PackId}
    }catch{
        $failed=$_
        $failure=$_.Exception
        Write-EccModEvent $Trace ERROR 'Mod change stopped. Checking for changes to undo.'
        if($applied.Count){
            try{Undo-EccModFiles $dest $backup $applied $Kind -ManagedJar:$manage -ActivePack:$activePack}
            catch{Refuse 'Mod rollback needs manual review. Keep the backup and check for external edits.'}
            Write-EccModEvent $Trace CONTEXT 'Reverted files written by the interrupted operation.'
        }
        if($prepared){
            $entry.Status='RolledBack'
            try{Save-EccModIndex $history}catch{Refuse 'An interrupted mod operation needs recovery. Keep the backup and refresh history.'}
        }
        if($failure -is [OperationCanceledException] -or $failure -is [IO.InvalidDataException]){throw $failure}
        Refuse 'Mod file access failed. Check available space, file locks and permissions.'
    }finally{
        if($lease){$lease.Dispose()}
        if($scratch){
            try{Remove-EccModScratch $scratch $rows}
            catch{Write-EccModEvent $Trace ERROR 'Inspect the temporary mod staging folder before retrying.'}
        }
        if($script:eccWork){Complete-EccSpan $span $watch $failed}
        Write-EccModEvent $Trace PERF $span $watch.Elapsed.TotalMilliseconds
    }
}

function Remove-EccModScratch($Scratch,$Rows){
    # Delete only named files and empty directories from this operation.
    $dirs=@{}
    foreach($item in $Rows){
        $path=LocalPath "$Scratch\$($item.Path)"
        if([IO.File]::Exists($path)){
            if((Get-EccModHash $path) -ne $item.After){Refuse 'Modified temporary files require review.'}
            [IO.File]::Delete($path)
        }
        $dir=[IO.Path]::GetDirectoryName($path)
        while($dir -and $dir -ne $Scratch){$dirs[$dir]=$true;$dir=[IO.Path]::GetDirectoryName($dir)}
    }
    foreach($dir in ($dirs.Keys|Sort-Object Length -Descending)){
        if([IO.Directory]::Exists($dir)){[IO.Directory]::Delete((LocalPath $dir),$false)}
    }
    [IO.Directory]::Delete((LocalPath $Scratch),$false)
}
