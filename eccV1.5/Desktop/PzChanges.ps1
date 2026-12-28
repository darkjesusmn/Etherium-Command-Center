# The bridge owns the stopped-server guard and profile lock. The inventory must
# be a fresh server-side scan. Never use a client-supplied file or directory.
function Set-PzMod {
    param([Parameter(Mandatory)]$Inventory,[Parameter(Mandatory)]$Request)
    $watch=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    try{
        $op=[string]$Request.op
        $id=[string]$Request.modId
        $workshop=[string]$Request.workshopId
        $batch=$null -ne $Request.selection
        if($batch){
            if($op -cnotin 'Enable','Disable' -or $id -or $workshop -or !$Inventory.complete -or
               $Request.selection -isnot [array] -or !$Request.selection.Count -or $Request.selection.Count -gt 4096){
                Refuse 'Refresh the complete inventory and select 1 to 4096 mods.'
            }
        }
        elseif($op -cnotin 'Enable','Disable','Uninstall' -or (!$id -and (!$workshop -or $op -ne 'Uninstall')) -or
           $id -match '[;\\\x00-\x1f\u0085\u2028\u2029]' -or $id.Trim() -cne $id -or ($workshop -and $workshop -notmatch '\A[1-9][0-9]{0,19}\z')){
            Refuse 'Select a valid mod from the current inventory.'
        }
        if(!$Inventory.configPath -or !$Inventory.configHash){Refuse 'Select a server INI in the profile before changing mods.'}
        if(!$Inventory.complete){Refuse 'Resolve the scan warnings before changing mods.'}
        if($Inventory.configHash -cne [string]$Request.configHash){Refuse 'The server INI changed. Refresh Mods & Workshop first.'}
        $path=Local $Inventory.configPath
        $dir=[IO.Path]::GetDirectoryName($path)
        $name=[IO.Path]::GetFileName($path)
        if($path -cne $Inventory.configPath -or [IO.Path]::GetExtension($path) -ne '.ini' -or
           [Ecc.ConfigFiles]::PathFor($dir,$name) -cne $path){Refuse 'Select a local server INI file.'}
        $source=[Ecc.ConfigFiles]::Read($path,$null)
        if($source.Hash -cne $Inventory.configHash){Refuse 'The server INI changed. Refresh Mods & Workshop first.'}
        if($batch){
            $lookup=@{};$selected=@{};$enabled=@{}
            foreach($m in $Inventory.mods){
                if(!$m.id){continue}
                if($lookup.ContainsKey($m.id)){$lookup[$m.id]=$null}else{$lookup[$m.id]=$m}
                if($m.enabled){$enabled[$m.id]=$true}
            }
            $rows=@(foreach($choice in $Request.selection){
                $key=[string]$choice.id
                $m=$lookup[$key]
                if(!$key -or $key.Trim() -cne $key -or $key -match '[;\\\x00-\x1f]' -or !$m -or $m.ambiguous -or
                   $m.id -cne $key -or [string]$m.workshopId -cne [string]$choice.workshopId -or $selected.ContainsKey($key) -or
                   ($op -eq 'Enable' -and (!$m.installed -or $m.enabled)) -or ($op -eq 'Disable' -and !$m.enabled)){
                    Refuse 'A selected mod changed, is ambiguous or is no longer eligible. Refresh and select again.'
                }
                $selected[$key]=$true
                if($op -eq 'Enable'){$enabled[$key]=$true}else{$enabled.Remove($key)}
                $m
            })
            foreach($m in $Inventory.mods){
                if(!$enabled[$m.id]){continue}
                foreach($dependency in $m.requires){
                    if(!$enabled[$dependency] -and (($op -eq 'Disable' -and $selected[$dependency]) -or ($op -eq 'Enable' -and $selected[$m.id]))){
                        Refuse "Mod $($m.id) requires $dependency. Review the selection."
                    }
                }
            }
            $text=Edit-PzKeys $source.Text $source.NewLine $op '' '' $null $false $rows
            if($text -ceq $source.Text){Refuse 'No matching changes. Refresh the inventory.'}
            $saved=[Ecc.ConfigFiles]::Save($dir,$name,$text,$source.Hash,$source.CodePage,$source.Bom,$null)
            $backup=[IO.Path]::GetFileName($saved.Backup)
            $failed=$false
            return @{message="$($op)d $($rows.Count) mods for the next start. INI backup: $backup";configHash=$saved.Hash;backupName=$backup}
        }
        $targets=@($Inventory.mods | Where-Object { [string]$_.id -ceq $id -and [string]$_.workshopId -ceq $workshop })
        if($targets.Count -ne 1 -or $targets[0].ambiguous){Refuse 'The mod is missing or ambiguous. Refresh and check duplicate IDs.'}
        $target=$targets[0]
        if($op -eq 'Enable' -and (!$target.installed -or $target.enabled)){Refuse 'Select a disabled mod installed on this server.'}
        if($op -eq 'Enable' -and $target.requires.Count){
            $enabledIds=@($Inventory.mods|Where-Object enabled|ForEach-Object id)
            foreach($dependency in $target.requires){
                if($dependency -notin $enabledIds){Refuse 'This mod requires another mod. Enable its dependencies first or use a bulk selection.'}
            }
        }
        if($op -eq 'Disable' -and !$target.enabled){Refuse 'Select an enabled mod.'}
        if($op -eq 'Uninstall'){
            if(!$target.enabled -and !$target.subscribed){Refuse 'This mod is already absent from the server INI.'}
        }
        $shared=$false
        foreach($m in $Inventory.mods){
            if(!$m.enabled -or $m.id -ceq $id){continue}
            if($id -and $op -ne 'Enable' -and $m.requires -contains $id){Refuse 'Another enabled mod requires this mod. Disable the dependent mod first.'}
            if($workshop -and $m.workshopId -ceq $workshop){$shared=$true}
        }
        if($op -eq 'Uninstall' -and $shared -and !$target.enabled){
            Refuse 'This Workshop item still supplies another enabled mod. Its files and subscription must stay in place.'
        }
        $removeWorkshop=$op -eq 'Uninstall' -and $target.subscribed -and !$shared
        $text=Edit-PzKeys $source.Text $source.NewLine $op $id $workshop $target $removeWorkshop
        if($text -ceq $source.Text){Refuse 'No matching change was found. Refresh Mods & Workshop.'}
        $saved=[Ecc.ConfigFiles]::Save($dir,$name,$text,$source.Hash,$source.CodePage,$source.Bom,$null)
        $message=switch($op){
            Enable {'Enabled in the server INI. Changes apply on the next start.'}
            Disable {'Disabled in the server INI. Workshop subscriptions and files were kept.'}
            Uninstall {
                if($shared){'Removed from this server. Another enabled mod still uses the Workshop item.'}
                else{'Removed from the server INI. Local and Steam cache files were kept.'}
            }
        }
        $failed=$false
        return @{message=$message;configHash=$saved.Hash;backupName=[IO.Path]::GetFileName($saved.Backup)}
    }catch{$failed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Set-PzMod' $watch $failed}
    }
}

function Edit-PzKeys($text,$newline,$op,$id,$workshop,$target,$removeWorkshop,$batchRows=$null){
        # Preserve line endings, key spelling, spacing, unrelated keys, comments,
        # token order and the Build 42 backslash notation of existing entries.
        $lines=[regex]::Split($text,'(\r\n|\n|\r)')
        $keys=@{}
        for($i=0;$i -lt $lines.Length;$i+=2){
            if($lines[$i] -match '^([ \t]*(Mods|WorkshopItems)[ \t]*=[ \t]*)(.*?)([ \t]*)$'){
                $key=$Matches[2]
                if($keys.ContainsKey($key)){Refuse 'Duplicate Mods or WorkshopItems key. Resolve the duplicate in Config Editor first.'}
                $keys[$key]=@{index=$i;head=$Matches[1];value=$Matches[3];tail=$Matches[4]}
            }
        }
        if(!$batchRows){$batchRows=@(@{id=$id;workshopId=$workshop;versions=$target.versions})}
        foreach($key in 'Mods','WorkshopItems'){
            $mods=$key -eq 'Mods'
            if(!$mods -and !$removeWorkshop -and $op -ne 'Enable'){continue}
            $wanted=[ordered]@{}
            foreach($row in $batchRows){
                $value=if($mods){$row.id}else{$row.workshopId}
                if($value){$wanted[[string]$value]=$row}
            }
            if(!$wanted.psbase.Count){continue}
            $slot=$keys[$key]
            $tokens=[Collections.Generic.List[string]]::new()
            $seen=@{}
            $slash=$false
            if($slot){
                foreach($entry in $slot.value.Split(';')){
                    $clean=$entry.Trim()
                    if($mods -and $clean.StartsWith('\')){$slash=$true}
                    if($mods){$clean=$clean.TrimStart('\')}
                    if($wanted.Contains($clean)){
                        $seen[$clean]=$true
                        if($op -ne 'Enable'){continue}
                    }
                    $tokens.Add($entry)
                }
            }
            if($op -eq 'Enable'){
                foreach($token in $wanted.psbase.Keys){
                    if($seen[$token]){continue}
                    $newToken=$token
                    if($mods -and ($slash -or ($wanted[$token].versions -match '^42(\.|$)'))){$newToken='\'+$token}
                    if($tokens.Count -and !$tokens[-1].Trim()){$tokens[$tokens.Count-1]=$newToken}
                    else{$tokens.Add($newToken)}
                }
            }elseif(!$seen.psbase.Count -and $op -eq 'Uninstall'){continue}
            elseif($seen.psbase.Count -ne $wanted.psbase.Count){Refuse 'One or more selected IDs are missing from the INI. Refresh the inventory.'}
            $value=$tokens -join ';'
            if($slot){$lines[$slot.index]=$slot.head+$value+$slot.tail}
            else{
                $addition=$key+'='+$value
                if($lines[-1].Length){$lines[-1]+=$newline+$addition}
                else{$lines[-1]=$addition+$newline}
            }
        }
        return ($lines -join '')
}

function Add-PzSelection($Inventory,$Request,$Rows,[string]$WorkshopId){
    $watch=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    try{
        if(!$Inventory.configPath -or !$Inventory.configHash -or $Inventory.configHash -cne $Request.configHash){
            Refuse 'Refresh Mods & Workshop and confirm the active server INI before adding mods.'
        }
        if(!$Inventory.complete){Refuse 'Resolve the scan warnings before adding mods.'}
        if($WorkshopId -and ($WorkshopId -cnotmatch '\A[1-9][0-9]{0,19}\z' -or ![uint64]::TryParse($WorkshopId,[ref]([uint64]0)))){Refuse 'Invalid Workshop item.'}
        $path=Local $Inventory.configPath
        $dir=[IO.Path]::GetDirectoryName($path)
        $name=[IO.Path]::GetFileName($path)
        if($name -notmatch '\.ini$' -or [Ecc.ConfigFiles]::PathFor($dir,$name) -cne $path){Refuse 'Invalid server INI.'}
        $source=[Ecc.ConfigFiles]::Read($path,$null)
        if($source.Hash -cne $Inventory.configHash){Refuse 'The server INI changed. Refresh before adding mods.'}
        $text=$source.Text
        $ids=@($Request.modIds)
        if(!$ids.Count -or $ids.Count -gt 4096){Refuse 'Choose 1 to 4096 mod IDs.'}
        $selected=@{}
        $selection=[Collections.Generic.List[object]]::new()
        $enabledIds=@($Inventory.mods|Where-Object enabled|ForEach-Object id)
        foreach($id in $ids){
            if($id -isnot [string] -or !$id -or $id.Length -gt 200 -or $id -match '[;\\\x00-\x1f\u0085\u2028\u2029]' -or $id.Trim() -cne $id){Refuse 'Choose a valid mod ID.'}
            if($selected.ContainsKey($id)){Refuse 'Choose each mod ID only once.'}
            $selected[$id]=$true
            $matchesForId=@($Rows|Where-Object {$_.id -ceq $id})
            if($matchesForId.Count -ne 1 -and ($Rows.Count -or !$WorkshopId)){Refuse 'The available mod IDs changed. Refresh the preview.'}
            $target=$matchesForId[0]
            foreach($existing in $Inventory.mods){
                if($existing.id -eq $id -and $existing.installed -and ($existing.ambiguous -or $existing.workshopId -ne $WorkshopId)){
                    Refuse 'Another installation already supplies this mod ID. Check the installed list.'
                }
            }
            foreach($dep in $target.requires){
                if($dep -and $dep -notin $ids -and $dep -notin $enabledIds){
                    Refuse 'A required mod is missing. Enable dependencies first or include them in the selection.'
                }
            }
            $selection.Add(@{id=$id;workshopId=$WorkshopId;versions=$target.versions})
        }
        $text=Edit-PzKeys $text $source.NewLine 'Enable' '' '' $null $false $selection.ToArray()
        $saved=$null
        if($text -cne $source.Text){
            $saved=[Ecc.ConfigFiles]::Save($dir,$name,$text,$source.Hash,$source.CodePage,$source.Bom,$null)
        }
        $failed=$false
        $message=if(!$saved){'Selected IDs are already configured.'}elseif($WorkshopId){'Added to the server INI. Project Zomboid will request the Workshop files on the next Steam-enabled start.'}else{'Added local mods to the server INI.'}
        return @{message=$message;backupName=[IO.Path]::GetFileName($saved.Backup)}
    }catch{$failed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Add-PzSelection' $watch $failed}
    }
}
