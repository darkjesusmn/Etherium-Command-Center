# Dot-sourced in the game-tools worker. No mod Lua, scripts or executable code are loaded.
function Get-PzInventory {
    param([hashtable]$Profile,[string]$Folder)
    $timer=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    try {
        $warnings=[Collections.Generic.List[string]]::new()
        $mods=[Collections.Generic.List[object]]::new()
        $result=@{configPath='';configHash='';complete=$true;directories=0;metadata=0}
        $enabled=@{};$packages=@{};$candidates=@{};$locations=@{};$roots=@{}
        $server=[string]$Profile.ServerName
        $arguments=[string]$Profile.LaunchArgs
        if($arguments -match '(?:^|\s)-servername(?:=|\s+)(?:"([^"]+)"|(\S+))'){
            $server=($Matches[1]+$Matches[2])
        }
        $cache=''
        if($arguments -match '(?:^|\s)-cachedir(?:=|\s+)(?:"([^"]+)"|(\S+))'){
            $cache=Local ([IO.Path]::Combine($Folder,($Matches[1]+$Matches[2])))
        }
        $configured=[string]$Profile.EccDesktop.config
        if($configured -match '\.ini$'){
            $configured=Local ([IO.Path]::Combine($Folder,$configured))
            $locations[[IO.Path]::GetDirectoryName($configured)]=$true
            if([IO.File]::Exists($configured)){$result.configPath=$configured}
            else{$warnings.Add('The saved server INI was not found. Check Profile Editor before changing mods.')}
        }else{$configured=''}
        if($cache){$locations["$cache\Server"]=$true}
        foreach($dir in @($Profile.ConfigRoot)+@($Profile.ConfigRoots)){
            if($dir){$locations[(Local $dir)]=$true}
        }
        if(!$locations.Count){$locations[(Local "$env:USERPROFILE\Zomboid\Server")]=$true}
        foreach($dir in $locations.Keys){
            if([IO.Path]::GetFileName($dir) -eq 'Server'){
                $roots["$([IO.Path]::GetDirectoryName($dir))\mods"]=$false
            }
            if($configured -or ![IO.Directory]::Exists($dir)){continue}
            $safe=Local $dir
            foreach($ini in [IO.DirectoryInfo]::new($safe).EnumerateFiles('*.ini')){
                if(($ini.Attributes -band [IO.FileAttributes]::ReparsePoint) -or ($server -and $ini.BaseName -ne $server)){continue}
                $candidates[$ini.FullName]=$true
            }
        }
        if(!$configured){
            if($candidates.Count -eq 1){$result.configPath=@($candidates.Keys)[0]}
            else{$warnings.Add('Select the active server INI in Profile Editor to see and edit enabled mods.')}
        }
        if($result.configPath){
            $source=[Ecc.ConfigFiles]::ReadExistingConfig($result.configPath,$null)
            $result.configHash=$source.Hash
            $settings=@{}
            foreach($line in $source.Text -split '[\r\n]+'){
                if($line -match '^\s*(Mods|WorkshopItems)\s*=\s*(.*?)\s*$'){
                    if($settings.ContainsKey($Matches[1])){
                        $warnings.Add("Duplicate $($Matches[1]) setting. Resolve duplicate lines before editing mods.")
                        $result.complete=$false
                    }
                    $settings[$Matches[1]]=$Matches[2]
                }
            }
            foreach($token in ([string]$settings.Mods).Split(';')){
                $id=$token.Trim().TrimStart('\')
                if($id){$enabled[$id]=$true}
            }
            foreach($token in ([string]$settings.WorkshopItems).Split(';')){
                $wid=$token.Trim()
                if($wid -match '\A[1-9][0-9]{0,19}\z' -and [uint64]::TryParse($wid,[ref]([uint64]0))){$packages[$wid]=$true}
                elseif($wid){$result.complete=$false;$warnings.Add('WorkshopItems contains an invalid Steam ID. Check the server INI.')}
            }
        }

        # Match the existing spawner's roots, including the enclosing Steam library.
        $roots["$Folder\mods"]=$false
        $roots["$Folder\steamapps\workshop\content\108600"]=$true
        for($parent=[IO.Directory]::GetParent($Folder);$parent;$parent=$parent.Parent){
            if($parent.Name -eq 'steamapps'){$roots["$($parent.FullName)\workshop\content\108600"]=$true}
        }
        $seen=@{};$byId=@{};$byWorkshop=@{};$records=@{}
        $skipped=0;$bad=0
        foreach($rootPath in $roots.Keys){
            try{$safe=Local $rootPath}catch{$skipped++;continue}
            if(![IO.Directory]::Exists($safe)){continue}
            $stack=[Collections.Generic.Stack[IO.DirectoryInfo]]::new()
            $stack.Push([IO.DirectoryInfo]::new($safe))
            while($stack.Count){
                $dir=$stack.Pop()
                if($seen[$dir.FullName]){continue}
                $seen[$dir.FullName]=$true
                try{
                    if($dir.Attributes -band [IO.FileAttributes]::ReparsePoint){$skipped++;continue}
                    $result.directories++
                    foreach($child in $dir.EnumerateDirectories()){$stack.Push($child)}
                    foreach($info in $dir.EnumerateFiles('mod.info')){
                        if($info.Name -ne 'mod.info'){continue}
                        if(($info.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $info.Length -gt 1MB){$skipped++;continue}
                        $result.metadata++
                        $meta=@{};$conflictingId=$false
                        foreach($line in [IO.File]::ReadLines($info.FullName)){
                            if($line -match '^\s*(id|name|require|author|description|modversion|version)\s*=\s*(.*?)\s*$'){
                                $field=$Matches[1];$value=$Matches[2]
                                if($field -eq 'id' -and $meta.ContainsKey('id') -and $meta.id -cne $value){$conflictingId=$true}
                                $meta[$field]=$value
                            }
                        }
                        if($conflictingId){
                            $warnings.Add('Conflicting IDs in a mod.info file. Resolve the duplicate ID before editing mods.')
                            $result.complete=$false
                            $meta.id=''
                        }
                        $wid=''
                        if($roots[$rootPath]){
                            if($dir.FullName.Substring($safe.Length) -notmatch '^\\([1-9][0-9]{0,19})(?:\\|$)' -or
                               ![uint64]::TryParse($Matches[1],[ref]([uint64]0))){$skipped++;continue}
                            $wid=$Matches[1]
                        }
                        $id=([string]$meta.id).Trim().TrimStart('\')
                        if($id.Length -gt 200 -or $id -match '[;\\\x00-\x1f\u0085\u2028\u2029]'){$id=''}
                        $baseDir=$dir;$version=''
                        if($dir.Name -match '^(common|[0-9]+(?:\.[0-9]+)*)$' -and $dir.Parent -and $dir.Parent.FullName -ne $safe){
                            $baseDir=$dir.Parent;$version=$dir.Name
                        }
                        $key=$baseDir.FullName+'|'+$id
                        if(!$records[$key]){
                            $name=if($meta.name){$meta.name}elseif($id){$id}else{$baseDir.Name}
                            $row=@{id=$id;name=$name;workshopId=$wid;folder=$baseDir.FullName;installed=$true;
                                enabled=!!$enabled[$id];subscribed=!!$packages[$wid];versions=@();requires=@();ambiguous=!$id;shared=$false}
                            $records[$key]=$row
                            $mods.Add($row)
                            if(!$id){$bad++}
                            elseif($byId[$id]){$row.ambiguous=$true;$byId[$id].ambiguous=$true}
                            else{$byId[$id]=$row}
                            if($wid){
                                if(!$byWorkshop[$wid]){$byWorkshop[$wid]=@{}}
                                $byWorkshop[$wid][$id]=$true
                            }
                        }
                        $row=$records[$key]
                        # Build directories describe compatibility. A release version
                        # must come from mod.info and agree across installed builds.
                        if($meta.modversion){$meta.version=$meta.modversion}
                        foreach($field in 'version','author','description'){
                            if(!$meta[$field]){continue}
                            $limit=switch($field){version{80} author{128} description{600}}
                            $value=($meta[$field] -replace '[\x00-\x1f]+',' ').Trim()
                            if($value.Length -gt $limit){
                                if($field -eq 'version'){continue}
                                $value=$value.Substring(0,$limit-3)+'...'
                            }
                            if(!$row.ContainsKey($field)){$row[$field]=$value}
                            elseif($row[$field] -cne $value){$row[$field]=''}
                        }
                        if($version -and $version -notin $row.versions){$row.versions+=$version}
                        foreach($dep in ([string]$meta.require -split '[,;]')){
                            $dep=$dep.Trim().TrimStart('\')
                            if($dep -and $dep -notin $row.requires){$row.requires+=$dep}
                        }
                    }
                }catch [System.IO.IOException]{$skipped++}
                catch [System.UnauthorizedAccessException]{$skipped++}
            }
        }
        foreach($row in $mods){
            if($row.workshopId){$row.shared=($byWorkshop[$row.workshopId].psbase.Count -gt 1)}
        }
        foreach($id in $enabled.psbase.Keys){
            if(!$byId[$id]){
                $mods.Add(@{id=$id;name=$id;workshopId='';installed=$false;enabled=$true;subscribed=$false;folder='';ambiguous=$false;shared=$false;versions=@();requires=@()})
            }
        }
        foreach($wid in $packages.Keys){
            if(!$byWorkshop[$wid]){
                $mods.Add(@{id='';name="Workshop $wid";workshopId=$wid;installed=$false;enabled=$false;subscribed=$true;folder='';ambiguous=$false;shared=$false;versions=@();requires=@()})
            }
        }
        if($bad){$warnings.Add("$bad installed mod entries have missing or invalid IDs. Check their mod.info files.")}
        if($skipped){$warnings.Add("$skipped linked, invalid, oversized or unreadable entries were skipped. Check the mod folders before editing.");$result.complete=$false}
        $result.mods=$mods.ToArray()
        $result.warnings=$warnings.ToArray()
        $failed=$false
        if(!$result.complete){
            # Preserve the partial inventory and warnings for the editor.
            $failed=[Management.Automation.ErrorRecord]::new(
                [IO.InvalidDataException]::new('Incomplete mod inventory.'),
                'IncompleteInventory',[Management.Automation.ErrorCategory]::InvalidData,$null)
        }
        return $result
    }catch{$failed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Get-PzInventory' $timer $failed}
    }
}
