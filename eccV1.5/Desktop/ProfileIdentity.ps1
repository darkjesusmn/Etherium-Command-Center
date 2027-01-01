# Called under the profile writer lock and the host's layout and Discord gates.
function Assert-ProfileDetached($Prefix,[scriptblock]$Commit) {
    Update-ProfileIdentity -Old $Prefix -New '' -Commit $Commit
}
function Update-ProfileIdentity($Old,$New,[scriptblock]$Commit) {
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    Assert-EccPortableStorage $Root
    $configDir=LocalPath (Join-Path $Root 'Config')
    [void][IO.Directory]::CreateDirectory($configDir)
    $lockFile=Join-Path $configDir 'DesktopOperations.json.lock'
    if([IO.File]::Exists($lockFile) -and ([IO.File]::GetAttributes($lockFile) -band [IO.FileAttributes]::ReparsePoint)){Fail 'Operations lock must be a local file.'}
    try{$scheduleGuard=[IO.File]::Open($lockFile,'OpenOrCreate','ReadWrite','None')}
    catch{Fail 'Operations is busy. Retry the profile change shortly.'}
    $undo=[Collections.Stack]::new()
    try{
        foreach($filename in 'DesktopOperations.json','DesktopLayouts.json'){
            $path=Join-Path $configDir $filename
            if(![IO.File]::Exists($path)){continue}
            if([IO.File]::GetAttributes($path) -band [IO.FileAttributes]::ReparsePoint){Fail 'Profile dependencies must be local files.'}
            $original=[Ecc.ConfigFiles]::Read($path,$null)
            $doc=ConvertFrom-Json -InputObject $original.Text
            if($filename -eq 'DesktopOperations.json'){
                if($doc.schema -ne 1 -or $doc.schedules -isnot [array] -or $doc.history -isnot [array]){Fail 'Review the Operations file before changing this profile.'}
                if($New -and $doc.schedules.Where({$_.prefix -eq $New}).Count){Fail 'The new prefix already has schedules.'}
                $affected=$doc.schedules.Where({$_.prefix -eq $Old})
                if(!$affected.Count){continue}
                if(!$New){Fail 'Remove this profile schedules in Operations before removing the profile.'}
                # Preserve history and prior approval hashes. Review and re-save before resuming.
                foreach($entry in $affected){$entry.prefix=$New;$entry.enabled=$false;$entry.version++}
            }else{
                if(!$New){continue}
                $oldKey=$request.id+'-'+$Old
                $newKey=$request.id+'-'+$New
                if($doc.PSObject.Properties[$newKey]){Fail 'A desktop layout already uses this prefix.'}
                if(!$doc.PSObject.Properties[$oldKey]){continue}
                Add-Member -InputObject $doc -MemberType NoteProperty -Name $newKey -Value $doc.$oldKey
                $doc.PSObject.Properties.Remove($oldKey)
            }
            $json=ConvertTo-Json -InputObject $doc -Depth 64 -Compress
            Assert-EccPortableStorage $Root
            $savedFile=[Ecc.ConfigFiles]::SaveOwned($configDir,$filename,$json,$original.Hash,65001,($filename -eq 'DesktopOperations.json'),$null)
            $undo.Push(@{name=$filename;before=$original;after=$savedFile.Hash})
        }
        Assert-EccPortableStorage $Root
        return (& $Commit)
    }catch{
        $rollbackFailed=$false
        while($undo.Count){
            $change=$undo.Pop()
            try{
                Assert-EccPortableStorage $Root
                [void][Ecc.ConfigFiles]::SaveOwned($configDir,$change.name,$change.before.Text,$change.after,$change.before.CodePage,$change.before.Bom,$null)
            }
            catch{$rollbackFailed=$true}
        }
        if($rollbackFailed){Fail 'Could not roll back a profile dependency. Review Operations and desktop layout backups before continuing.'}
        throw
    }finally{$scheduleGuard.Dispose()}

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Update-ProfileIdentity' $eccSpan $eccFailed}
    }
}
