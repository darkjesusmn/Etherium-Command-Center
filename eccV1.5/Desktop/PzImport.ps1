# Dot-sourced only by GameToolsBridge. The host supplies a native file selection.
# Materialize ordinary files into a unique stage, never loading code from a mod.
function Import-PzLocal {
    param([hashtable]$Profile,[string]$Folder,$Inventory,$Request,[string]$EccRoot)
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    $stage=$null
    $archive=$archiveInput=$null
    $published=[Collections.Generic.List[object]]::new()
    $committed=$false
    try{
        if($Request.op -cnotin 'PreviewImport','Import'){Refuse 'Invalid import operation.'}
        $preview=$Request.op -ceq 'PreviewImport'
        if(!$Inventory.configPath -or !$Inventory.configHash -or $Inventory.configHash -cne [string]$Request.configHash){
            Refuse 'Refresh Mods & Workshop and select the active server INI before importing.'
        }
        if(!$preview -and !$Inventory.complete){Refuse 'Resolve the scan warnings before importing mods.'}
        $path=[string]$Request.importPath
        if(!$path -or (Local $path) -cne $path){Refuse 'Choose a ZIP or a folder on a local drive.'}
        $isFolder=[IO.Directory]::Exists($path)
        if(!$isFolder -and ([IO.Path]::GetExtension($path) -ne '.zip' -or ![IO.File]::Exists($path))){
            Refuse 'Choose a ZIP or an extracted folder containing mod.info.'
        }
        if(!$isFolder -and [IO.FileInfo]::new($path).LinkType){Refuse 'Linked archives cannot be imported.'}
        $server=[IO.Path]::GetDirectoryName($Inventory.configPath)
        if($Profile.LaunchArgs -match '(?:^|\s)-cachedir(?:=|\s+)(?:"([^"]+)"|(\S+))'){
            $cache=Local ([IO.Path]::Combine($Folder,($Matches[1]+$Matches[2])))
        }elseif([IO.Path]::GetFileName($server) -eq 'Server'){
            $cache=Local ([IO.Path]::GetDirectoryName($server))
        }else{
            Refuse 'Set the Project Zomboid cache directory or choose a server INI inside its Server folder.'
        }
        $destination=Local "$cache\mods"
        if(![IO.Directory]::Exists($cache)){Refuse 'The configured server cache directory was not found.'}
        foreach($protected in $Folder,$cache){
            if(("$path\").StartsWith("$protected\",[StringComparison]::OrdinalIgnoreCase) -or
               ($isFolder -and ("$protected\").StartsWith("$path\",[StringComparison]::OrdinalIgnoreCase))){
                Refuse 'Select the original mod download outside the server and cache folders.'
            }
        }
        if(("$EccRoot\").StartsWith("$cache\",[StringComparison]::OrdinalIgnoreCase) -or
           ($cache.StartsWith("$EccRoot\",[StringComparison]::OrdinalIgnoreCase) -and
            $cache.Substring($EccRoot.Length+1) -notmatch '^(Games|Servers)\\[^\\]+')){
            Refuse 'Choose a dedicated server cache separate from ECC application files.'
        }
        $entries=[Collections.Generic.List[object]]::new()
        $names=@{}
        $total=0L
        $stack=[Collections.Generic.Stack[IO.DirectoryInfo]]::new()
        if($isFolder){
            $stack.Push([IO.DirectoryInfo]::new($path))
        }else{
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            $archiveInput=[IO.File]::OpenRead($path)
            [Ecc.ModStageIO]::EnsureRegular($archiveInput)
            $archive=[IO.Compression.ZipArchive]::new($archiveInput,'Read',$true)
        }
        do{
            $items=if($isFolder){$stack.Pop().EnumerateFileSystemInfos()}else{$archive.Entries}
            foreach($item in $items){
                if($isFolder){
                    if(($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -or ($item -is [IO.FileInfo] -and $item.LinkType)){
                        Refuse 'Linked folders and files cannot be imported.'
                    }
                    $isDirectory=$item -is [IO.DirectoryInfo]
                    $relative=$item.FullName.Substring($path.Length+1)
                }else{
                    $kind=($item.ExternalAttributes -shr 16) -band 0xf000
                    if(($item.ExternalAttributes -band 1024) -or $kind -notin 0,0x4000,0x8000){Refuse 'ZIP contains an unsupported link or special file.'}
                    $relative=$item.FullName.Replace('/','\')
                    $isDirectory=$relative.EndsWith('\')
                    if($isDirectory){$relative=$relative.Substring(0,$relative.Length-1)}
                }
                foreach($piece in $relative.Split('\')){
                    if(!$piece -or $piece -match '[:*?"<>|%\x00-\x1f]|[. ]$|^(CON|AUX|PRN|NUL|CONIN\$|CONOUT\$|COM[1-9\u00B9\u00B2\u00B3]|LPT[1-9\u00B9\u00B2\u00B3])(\.|$)'){
                        Refuse 'The mod contains an unsafe path. Check the original download.'
                    }
                }
                if($names.ContainsKey($relative)){Refuse 'Duplicate paths in the mod package.'}
                $names[$relative]=$true
                if($names.Count -gt 100000){Refuse 'Import exceeds the safety limit of 100,000 entries. Choose a smaller mod package.'}
                if($isDirectory){if($isFolder){$stack.Push($item)};continue}
                if($relative -match '\.(exe|dll|bat|cmd|com|msi|scr|pif|ps1|vbs|js|hta|lnk|url|sys|jar|reg)$'){
                    Refuse 'This package includes a program or shortcut. Choose only the game mod contents.'
                }
                $total+=$item.Length
                if($total -gt 4GB){Refuse 'Import exceeds 4 GiB expanded. Choose an individual mod.'}
                $entries.Add(@{relative=$relative;item=$item})
            }
        }while($stack.Count)
        if(!$EccRoot){Refuse 'Choose the ECC work directory before importing mods.'}
        $stageName=[guid]::NewGuid().ToString('N')
        $candidate=Resolve-EccModStageRoot $EccRoot "$EccRoot\Requirements\GameWork\ModStaging\$stageName"
        $null=[IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($candidate))
        [Ecc.ModStageIO]::Reserve($candidate)
        $stage=$candidate
        $manifest=[Collections.Generic.List[string]]::new()
        $buffer=[byte[]]::new(131072)
        foreach($entry in $entries){
            $target=[IO.Path]::GetFullPath("$stage\$($entry.relative)")
            if(!$target.StartsWith($stage+'\',[StringComparison]::OrdinalIgnoreCase)){Refuse 'A mod file is outside the staging directory.'}
            $null=[IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($target))
            if($isFolder){
                if((Local $entry.item.FullName) -cne $entry.item.FullName){Refuse 'Source folder changed during import.'}
                $inputStream=$entry.item.OpenRead()
            }else{$inputStream=$entry.item.Open()}
            try{
                if($isFolder){[Ecc.ModStageIO]::EnsureRegular($inputStream)}
                $output=[IO.File]::Open($target,'CreateNew','ReadWrite','None')
                try{
                    $remaining=$entry.item.Length
                    while(($n=$inputStream.Read($buffer,0,$buffer.Length)) -gt 0){
                        $remaining-=$n
                        if($remaining -lt 0){Refuse 'A mod file exceeded its declared size.'}
                        $output.Write($buffer,0,$n)
                    }
                    if($remaining){Refuse 'A mod file was incomplete. Download the mod again.'}
                    $output.Position=0
                    $sha=[Security.Cryptography.SHA256]::Create()
                    try{
                        $digest=[BitConverter]::ToString($sha.ComputeHash($output))
                        $entry.sha256=$digest.Replace('-','')
                        $manifest.Add($entry.relative+'|'+$digest)
                    }finally{$sha.Dispose()}
                }finally{$output.Dispose()}
            }finally{$inputStream.Dispose()}
        }
        $manifest.Sort([StringComparer]::Ordinal)
        $digest=[Ecc.ConfigFiles]::Hash([Text.Encoding]::UTF8.GetBytes(($manifest -join [char]10)))
        $ids=@{};$roots=@{}
        foreach($entry in $entries){
            if([IO.Path]::GetFileName($entry.relative) -ne 'mod.info'){continue}
            if($entry.item.Length -gt 1MB){Refuse 'Unusually large mod.info. Check the download.'}
            $meta=@{}
            foreach($line in [IO.File]::ReadLines("$stage\$($entry.relative)")){
                if($line -match '^\s*(id|name|require)\s*=\s*(.*?)\s*$'){$meta[$Matches[1]]=$Matches[2]}
            }
            $id=([string]$meta.id).Trim().TrimStart('\')
            if(!$id -or $id.Length -gt 200 -or $id -match '[;\\\x00-\x1f\u0085\u2028\u2029]'){Refuse 'A mod.info has an invalid or missing mod ID.'}
            $dir=[IO.Path]::GetDirectoryName("$stage\$($entry.relative)")
            $version=''
            if($dir -ne $stage -and [IO.Path]::GetFileName($dir) -match '^(common|[0-9]+(?:\.[0-9]+)*)$'){
                $version=[IO.Path]::GetFileName($dir)
                $dir=[IO.Path]::GetDirectoryName($dir)
            }
            if(($ids[$id] -and $ids[$id] -cne $dir) -or ($roots[$dir] -and $roots[$dir].id -cne $id)){
                Refuse 'This package contains conflicting mod IDs or versions. Choose an individual mod folder.'
            }
            if(!$roots[$dir]){
                $ids[$id]=$dir
                $roots[$dir]=@{id=$id;name=$(if($meta.name){$meta.name}else{$id});versions=@();requires=@()}
            }
            $row=$roots[$dir]
            if($version -and $version -notin $row.versions){$row.versions+=$version}
            foreach($dep in ([string]$meta.require -split '[,;]')){
                $dep=$dep.Trim().TrimStart('\')
                if($dep -and $dep -notin $row.requires){$row.requires+=$dep}
            }
        }
        if(!$ids.Count){Refuse 'No mod.info found. Choose the downloaded mod ZIP or folder.'}
        foreach($dir in $roots.Keys){
            for($parent=[IO.Path]::GetDirectoryName($dir);$parent;$parent=[IO.Path]::GetDirectoryName($parent)){
                if($roots.ContainsKey($parent)){Refuse 'Nested mod roots are ambiguous. Choose an individual mod.'}
            }
        }
        # A root mod.info does not authorize publishing its entire download.
        # Check every candidate before reserving even the first game directory.
        foreach($entry in $entries){
            $source="$stage\$($entry.relative)"
            $dir=[IO.Path]::GetDirectoryName($source)
            while($dir -and !$roots.ContainsKey($dir) -and $dir -ne $stage){$dir=[IO.Path]::GetDirectoryName($dir)}
            if(!$dir -or !$roots.ContainsKey($dir)){
                # Only descriptive download metadata may sit outside the selected mod trees.
                if($entry.relative -match '\A(?:(?:readme|license)(?:\.txt|\.md)?|workshop\.txt|preview\.png)\z'){continue}
                Refuse 'This package contains non-mod files outside its mod folders. Select a mods-only ZIP or an individual mod folder.'
            }
            $relative=Resolve-EccModRelativePath $source.Substring($dir.Length+1)
            if($relative -notmatch '\A(?:(?:common|[0-9]+(?:\.[0-9]+)*)\\)?(?:mod\.info|[^\\]+\.(?:png|jpe?g)|media\\.+\.(?:lua|txt|xml|json|png|jpe?g|dds|pack|tiles|lotheader|lotpack|bin|tmx|tsx|fbx|x|ogg|wav|bank))\z' -or
               $relative -match '(^|\\)(backups?|temp|cache|logs?|\.ecc[^\\]*)(\\|\.|\z)'){
                Refuse 'This mod includes unsupported files. Choose a mod.info folder with only game media and artwork, or follow the publisher instructions.'
            }
        }
        if($preview){
            $failed=$false
            return @{mods=@($roots.Values|Sort-Object name);importHash=$digest;files=$entries.Count;bytes=$total}
        }
        if($digest -cne $Request.importHash){Refuse 'The downloaded files changed. Preview the mod again.'}
        $claims=Get-EccLocalModClaims $EccRoot $cache ProjectZomboid
        $rows=[Collections.Generic.List[object]]::new()
        $plan=@{}
        foreach($id in $Request.modIds){
            $dir=$ids[$id]
            if(!$dir -or $roots[$dir].id -cne $id){Refuse 'Choose a mod from this package.'}
            if($Inventory.mods|Where-Object {$_.id -eq $id -and $_.installed}){Refuse 'This mod ID is already installed. Existing files were preserved.'}
            $leaf=if($dir -eq $stage){
                # Rootless archives still need a game mod folder. Prefer the published mod ID.
                if($id -cmatch '^[a-zA-Z0-9_-]{1,80}\z' -and $id -notmatch '^(con|prn|aux|nul|com[1-9]|lpt[1-9])$'){$id}else{'mod-'+$digest.Substring(0,16)}
            }else{[IO.Path]::GetFileName($dir)}
            $to=Local "$destination\$leaf"
            if($claims.ContainsKey($to)){Refuse 'This destination belongs to a local mod. Review Existing mods before importing.'}
            if($plan[$to] -or [IO.Directory]::Exists($to) -or [IO.File]::Exists($to)){Refuse 'A destination already exists. No existing mod will be overwritten.'}
            $plan[$to]=$dir
            $rows.Add($roots[$dir])
        }
        if(!$rows.Count){Refuse 'Select at least one mod to import.'}
        $null=[IO.Directory]::CreateDirectory($destination)
        foreach($to in $plan.Keys){
            $null=Local $to
            [Ecc.ModStageIO]::Reserve($to)
            $written=[Collections.Generic.List[object]]::new()
            $published.Add(@{files=$written;target=$to})
            $start=$plan[$to]+'\'
            foreach($entry in $entries){
                $source="$stage\$($entry.relative)"
                if(!$source.StartsWith($start,[StringComparison]::OrdinalIgnoreCase)){continue}
                $relative=Resolve-EccModRelativePath $source.Substring($start.Length)
                $row=@{Path=$relative;Before='';After=$entry.sha256}
                Set-EccModFile $source "$to\$relative" '' $entry.sha256 $written $row
            }
            if(!$written.Count){Refuse 'No files found for this local mod.'}
            Assert-EccModFolder $to $written
        }
        $change=Add-PzSelection -Inventory $Inventory -Request $Request -Rows $rows.ToArray() -WorkshopId ''
        $committed=$true
        $failed=$false
        return $change
    }catch [IO.InvalidDataException]{$failed=$_;throw}
    catch{$failed=$_;Refuse 'Could not import the local mod. Check the download, free space, paths and access permissions.'}
    finally{
        try{
            if($archive){$archive.Dispose()}
            if($archiveInput){$archiveInput.Dispose()}
            if(!$committed){
                foreach($move in $published){
                    $targetFolder=Local $move.target
                    $dirs=@{}
                    foreach($row in $move.files){
                        Remove-EccVerifiedModFile "$targetFolder\$($row.Path)" $row.After
                        $dir=[IO.Path]::GetDirectoryName($row.Path)
                        while($dir){$dirs[$dir]=$true;$dir=[IO.Path]::GetDirectoryName($dir)}
                    }
                    foreach($dir in ($dirs.Keys|Sort-Object Length -Descending)){
                        [IO.Directory]::Delete((Local "$targetFolder\$dir"),$false)
                    }
                    [IO.Directory]::Delete($targetFolder,$false)
                }
            }
        }catch{$failed=$_;throw}
        finally{
            if($stage -and [IO.Directory]::Exists($stage) -and [IO.Path]::GetFileName($stage) -ceq $stageName){
                Remove-EccModStage $EccRoot $stage
            }
            if($script:eccWork){Complete-EccSpan 'Import-PzLocal' $clock $failed}
        }
    }
}
