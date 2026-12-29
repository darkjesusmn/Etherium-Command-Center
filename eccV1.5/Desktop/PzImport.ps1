# Dot-sourced only by GameToolsBridge. The host supplies a native file selection.
# Materialize ordinary files into a unique stage, never loading code from a mod.
function Import-PzLocal {
    param([hashtable]$Profile,[string]$Folder,$Inventory,$Request,[string]$EccRoot)
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    $stage=$null
    $archive=$null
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
        if($isFolder -and ($cache -eq $path -or $cache.StartsWith($path+'\',[StringComparison]::OrdinalIgnoreCase))){
            Refuse 'Select a mod folder, not a directory containing the server cache.'
        }
        $entries=[Collections.Generic.List[object]]::new()
        $names=@{}
        $total=0L
        $stack=[Collections.Generic.Stack[IO.DirectoryInfo]]::new()
        if($isFolder){
            $stack.Push([IO.DirectoryInfo]::new($path))
        }else{
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            $archive=[IO.Compression.ZipFile]::OpenRead($path)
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
        $stageName='.ecc-pz-'+[guid]::NewGuid().ToString('N')
        $candidate=Local "$cache\$stageName"
        if([IO.Directory]::Exists($candidate)){Refuse 'Could not reserve a clean staging directory.'}
        $stage=[IO.Directory]::CreateDirectory($candidate).FullName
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
                    try{$manifest.Add($entry.relative+'|'+[BitConverter]::ToString($sha.ComputeHash($output)))}finally{$sha.Dispose()}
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
        if($preview){
            $failed=$false
            return @{mods=@($roots.Values|Sort-Object name);importHash=$digest;files=$entries.Count;bytes=$total}
        }
        if($digest -cne $Request.importHash){Refuse 'The downloaded files changed. Preview the mod again.'}
        $claims=@{}
        if([IO.Directory]::Exists((Local "$cache\ECC-Local-Mods"))){
            if(!$EccRoot){Refuse 'Check the local mod recovery history before importing.'}
            $claims=Get-EccLocalModClaims $EccRoot $cache ProjectZomboid
        }
        $rows=[Collections.Generic.List[object]]::new()
        $plan=@{}
        foreach($id in $Request.modIds){
            $dir=$ids[$id]
            if(!$dir -or $roots[$dir].id -cne $id){Refuse 'Choose a mod from this package.'}
            if($Inventory.mods|Where-Object {$_.id -eq $id -and $_.installed}){Refuse 'This mod ID is already installed. Existing files were preserved.'}
            $leaf=if($dir -eq $stage){'ECC-'+$digest.Substring(0,16)}else{[IO.Path]::GetFileName($dir)}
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
            [IO.Directory]::Move($plan[$to],$to)
            $published.Add(@{source=$plan[$to];target=$to})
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
            if(!$committed){
                foreach($move in $published){
                    $null=Local $move.target
                    [IO.Directory]::Move($move.target,$move.source)
                }
            }
            if($stage -and [IO.Directory]::Exists($stage) -and [IO.Path]::GetFileName($stage) -ceq $stageName){
                $null=Local $stage
                [IO.Directory]::Delete($stage,$true)
            }
        }catch{$failed=$_;throw}
        finally{
            if($script:eccWork){Complete-EccSpan 'Import-PzLocal' $clock $failed}
        }
    }
}
