[CmdletBinding()]
param([string]$DestinationDirectory='',[switch]$Desktop)
$ErrorActionPreference='Stop'
. "$PSScriptRoot\EccUpdateBackup.ps1"
$root=[IO.Path]::GetFullPath((Split-Path $PSScriptRoot))
Assert-EccToolRoot $root
if($Desktop -or ($DestinationDirectory -and !$root.Equals($DestinationDirectory.TrimEnd('\'),[StringComparison]::OrdinalIgnoreCase))){
    throw 'ECC creates shortcuts only in its portable folder. Run Create ECC shortcut.bat there.'
}
$operatorTraceFile=Join-Path $PSScriptRoot OperatorTrace.ps1
$operatorAction='Create the ECC shortcut'
$operatorClock=$null
$operatorFailure=$null
if(Test-Path -LiteralPath $operatorTraceFile){
    . $operatorTraceFile
    $operatorClock=Start-EccOperatorLog $operatorAction
}
try {
$shell=$null;$link=$null;$existing=$null;$check=$null;$temporary=$null
$folder=$null;$stageFolder=$null;$priorItem=$null;$newItem=$null;$verifyItem=$null
$primary=$null;$result=$null
# This standalone helper has no ECC logger. Keep a bounded caller-owned receipt
# so a saved shortcut is never reported as rolled back by a later cleanup error.
$receipt=@{Phase='validate';StagedSettingsVerified=$false;CommitAttempted=$false;CommitReturned=$false;CommitOutcome='not_attempted';CleanupComplete=$false;Cleanup=@()}
$cleanupErrors=[Collections.Generic.List[object]]::new()
try {
    $destination=$root
    $launcher=Join-Path $root 'Launch.vbs';$icon=Join-Path $root 'Config\Branding\ECC.ico'
    $wscript=Join-Path ([Environment]::GetFolderPath('Windows')) 'System32\wscript.exe'
    $preview=!(Test-Path -LiteralPath $launcher) -and (Test-Path -LiteralPath (Join-Path $root 'Start ECC Preview.exe') -PathType Leaf)
    if($preview){
        $launcher=Join-Path $root 'Start ECC Preview.exe'
        $target=$launcher
        $arguments=''
        $requiredFiles=@($launcher,$icon,(Join-Path $root 'Desktop\Start-Preview.ps1'))
        $path=Join-Path $destination 'Etherium Command Center Preview.lnk'
        $description='Etherium Command Center - generated preview launcher'
    }else{
        $target=$wscript
        $arguments='"'+$launcher+'"'
        $requiredFiles=@($launcher,(Join-Path $root 'Launch.ps1'),$icon,$wscript)
        $path=Join-Path $destination 'Etherium Command Center.lnk'
        $description='Etherium Command Center - generated portable launcher'
    }
    foreach($required in $requiredFiles){
        if($required -ne $wscript){Assert-EccBackupPath $required}
        if(-not [IO.File]::Exists($required)){throw "Required launcher file is missing: $required. Extract the complete ECC package first."}
    }
    Assert-EccBackupPath $path
    # WScript.Shell can convert a path through the local code page. It then
    # silently returns a blank shortcut for a file that actually exists.
    $unicode=($destination+$root) -cmatch '[^\x00-\x7f]'
    if($unicode){
        $shell=New-Object -ComObject Shell.Application
        $folder=$shell.NameSpace($destination)
        if(!$folder){throw 'Windows Shell could not open the shortcut destination. Check folder access.'}
    }else{$shell=New-Object -ComObject WScript.Shell}
    $receipt.Phase='inspect_existing'
    if(Test-Path -LiteralPath $path){
        $item=Get-Item -LiteralPath $path -Force
        if($item.PSIsContainer -or ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)){throw 'Shortcut destination is a directory or link. Choose a different folder.'}
        if($unicode){
            $priorItem=$folder.ParseName($item.Name)
            $existing=$priorItem.GetLink
            $priorTarget=$existing.Path
        }else{
            $existing=$shell.CreateShortcut($path)
            $priorTarget=$existing.TargetPath
        }
        $matchesLauncher=if($preview){
            [IO.Path]::GetFileName($priorTarget) -ieq 'Start ECC Preview.exe' -and !$existing.Arguments
        }else{
            [IO.Path]::GetFileName($priorTarget) -ieq 'wscript.exe' -and $existing.Arguments -match '(?i)Launch\.vbs"$'
        }
        if($existing.Description -cne $description -or !$matchesLauncher){
            throw 'An unrelated Etherium Command Center shortcut already exists. Rename it or choose a different destination; it has been kept.'
        }
    }
    # Stage beside the final shortcut so the commit stays on one volume.
    $temporary=Join-Path $root ('.ecc-shortcut-'+[guid]::NewGuid().ToString('N')+'.lnk')
    $receipt.Phase='prepare'
    $style=if($preview){1}else{7}
    if($unicode){
        # Shell.Application needs a real folder item. Stage only our temporary
        # file and verify it independently before replacing an ECC link.
        [IO.File]::Open($temporary,'CreateNew','Write','None').Dispose()
        $stageFolder=$shell.NameSpace($root)
        $newItem=$stageFolder.ParseName([IO.Path]::GetFileName($temporary))
        $link=$newItem.GetLink
        $link.Path=$target
        $link.SetIconLocation($icon,0)
        $link.ShowCommand=$style
    }else{
        $link=$shell.CreateShortcut($temporary)
        $link.TargetPath=$target;$link.IconLocation=$icon+',0';$link.WindowStyle=$style
    }
    $link.Arguments=$arguments;$link.WorkingDirectory=$root;$link.Description=$description
    $link.Save()
    $receipt.Phase='verify_staged'
    if($unicode){
        $verifyItem=$stageFolder.ParseName([IO.Path]::GetFileName($temporary))
        $check=$verifyItem.GetLink
        $savedTarget=$check.Path
        $savedIcon=''
        $index=$check.GetIconLocation([ref]$savedIcon)
        $savedIcon=$savedIcon+','+$index
    }else{
        $check=$shell.CreateShortcut($temporary)
        $savedTarget=$check.TargetPath
        $savedIcon=$check.IconLocation
    }
    if($savedTarget -ine $target -or [string]$check.Arguments -cne $arguments -or $check.WorkingDirectory.TrimEnd('\') -ine $root.TrimEnd('\') -or $savedIcon -ine ($icon+',0')){
        throw 'Windows did not retain the shortcut settings. The existing shortcut has been kept.'
    }
    $receipt.StagedSettingsVerified=$true
    Assert-EccToolRoot $root
    Assert-EccBackupPath $path
    Assert-EccBackupPath $temporary
    $receipt.Phase='commit';$receipt.CommitAttempted=$true;$receipt.CommitOutcome='unconfirmed'
    if([IO.File]::Exists($path)){
        if(!$existing){throw 'Shortcut destination changed during creation.'}
        [IO.File]::Replace($temporary,$path,[NullString]::Value)
    }else{[IO.File]::Move($temporary,$path)}
    $receipt.CommitReturned=$true;$receipt.CommitOutcome='returned';$receipt.Phase='result'
    $result=[pscustomobject]@{Shortcut=$path;Target=$target;Launcher=$launcher;Icon=$icon;WorkingDirectory=$root;Desktop=[bool]$Desktop;Outcome=$receipt}
} catch {
    $primary=$_
} finally {
    # Release each independently, then attempt owned temporary cleanup even if
    # a COM release failed. Never repeat commit or mask its original ErrorRecord.
    $owned=@(@{Stage='check';Value=$check},@{Stage='existing';Value=$existing},@{Stage='link';Value=$link})
    if($folder){$owned+=@(@{Stage='verifyItem';Value=$verifyItem},@{Stage='priorItem';Value=$priorItem},@{Stage='newItem';Value=$newItem},@{Stage='folder';Value=$folder})}
    if($stageFolder){$owned+=@{Stage='stageFolder';Value=$stageFolder}}
    foreach($entry in ($owned+@{Stage='shell';Value=$shell})){
        $outcome='not_owned'
        try{
            if($null -ne $entry.Value -and [Runtime.InteropServices.Marshal]::IsComObject($entry.Value)){
                $outcome='unconfirmed';[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($entry.Value);$outcome='returned'
            }
        }catch{$outcome='unconfirmed';$cleanupErrors.Add(@{Stage=$entry.Stage;ErrorRecord=$_})}
        $receipt.Cleanup+=,@{Stage=$entry.Stage;Outcome=$outcome}
    }
    $outcome='not_present'
    try{if($temporary -and [IO.File]::Exists($temporary)){$outcome='unconfirmed';[IO.File]::Delete($temporary);$outcome='returned'}}
    catch{$outcome='unconfirmed';$cleanupErrors.Add(@{Stage='temporary';ErrorRecord=$_})}
    $receipt.Cleanup+=,@{Stage='temporary';Outcome=$outcome}
    $receipt.CleanupComplete=($cleanupErrors.Count -eq 0)
}
if($primary -or $cleanupErrors.Count){
    # Preserve private causes on the caller's ErrorRecord, outside safe scalar
    # outcome metadata. A throwing move/replace has unconfirmed effects: do not
    # claim the previous shortcut survived or encourage blind creation retry.
    $message=if($receipt.CommitReturned){'ECC shortcut was saved, but setup cleanup did not complete. Do not recreate it solely to retry cleanup.'}elseif($receipt.CommitAttempted){'ECC shortcut save was attempted but its result is unconfirmed. Inspect the destination before retrying.'}else{'ECC shortcut failed before saving the destination. Run the helper from the extracted ECC folder in a writable location.'}
    $cause=if($primary){$primary.Exception}else{$cleanupErrors[0].ErrorRecord.Exception}
    $failure=[InvalidOperationException]::new($message,$cause)
    $failure.Data['EccShortcutOutcome']=$receipt
    if($primary){$failure.Data['EccShortcutPrimaryError']=$primary}
    $failure.Data['EccShortcutCleanupErrors']=$cleanupErrors.ToArray()
    $record=[Management.Automation.ErrorRecord]::new($failure,'EccShortcutSetupIncomplete',[Management.Automation.ErrorCategory]::InvalidResult,$null)
    # Windows PowerShell can unwind directly to finally from ThrowTerminatingError.
    # Preserve the failed outcome before returning the original record to the caller.
    $operatorFailure=$record
    $PSCmdlet.ThrowTerminatingError($record)
}
$result
} catch {
    $operatorFailure=$_
    throw
} finally {
    if($operatorClock){Stop-EccOperatorLog $operatorAction $operatorClock $operatorFailure}
}
