$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
Import-Module (Join-Path $PSScriptRoot Operations.psm1)
Import-Module (Join-Path $PSScriptRoot TranscriptCapture.psm1)
Import-Module (Join-Path $PSScriptRoot DiagnosticPolicy.psm1)

function Get-EccTranscriptPlan {
    param([string]$Path,[long]$MaxBytes)
    if(-not [IO.Path]::IsPathRooted($Path)){throw 'Transcript path must be absolute.'}
    try{$file=Get-Item -LiteralPath $Path -ErrorAction Stop}catch{
        if($_.CategoryInfo.Category -eq 'ObjectNotFound'){return @{Success=$true;Rotate=$false;Message='Transcript file is not present.'}}
        throw
    }
    if($file -isnot [IO.FileInfo]){throw 'Transcript path is not a file.'}
    $rotate=$file.Length -ge $MaxBytes
    $archive=if($rotate){Join-Path $file.DirectoryName ('console_'+[datetime]::Now.ToString('yyyyMMdd_HHmmss')+'_'+[guid]::NewGuid().ToString('N')+'.log')}else{''}
    return @{Success=$true;Rotate=$rotate;Archive=$archive;Message='Transcript inspection complete.'}
}
function Move-EccTranscriptArchive {
    param([string]$Path,[string]$Archive)
    if([IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($Path)) -ine [IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($Archive)) -or [IO.Path]::GetFileName($Archive) -notmatch '^console_\d{8}_\d{6}_[a-f0-9]{32}\.log$'){throw 'Transcript archive ownership could not be verified.'}
    Assert-EccPortableWrite $Path
    Assert-EccPortableWrite $Archive
    [IO.File]::Move($Path,$Archive)
    return @{Success=$true;Archive=$Archive;Message='Console transcript archived.'}
}
function Resume-EccConsoleTranscript {
    param([hashtable]$Slot,[hashtable]$SharedState)
    # The host command stays in the owning UI runspace; archive file IO belongs
    # to the existing worker. A returned resume does not verify earlier output.
    $started=[datetime]::UtcNow;$watch=[Diagnostics.Stopwatch]::StartNew()
    try{
        Assert-EccPortableWrite $Slot.Path
        Start-Transcript -LiteralPath $Slot.Path -Append -ErrorAction Stop|Out-Null
        $Slot.Paused=$false
        if($Slot.Capture){Set-EccTranscriptCaptureOutcome $Slot.Capture resume returned $started $watch.Elapsed.TotalMilliseconds -SharedState $SharedState}
    }catch{
        if($Slot.Capture){Set-EccTranscriptCaptureOutcome $Slot.Capture resume failed $started $watch.Elapsed.TotalMilliseconds start_failed other $SharedState}
        throw
    }
}
function Write-EccTranscriptError {
    param([hashtable]$SharedState,[string]$Message)
    if($null -ne $SharedState.LogQueue){$SharedState.LogQueue.Enqueue('['+[datetime]::Now.ToString('yyyy-MM-dd HH:mm:ss')+'][ERROR][Transcript] '+$Message)}
}
function Suspend-EccTranscriptForLogCleanup {
    param([hashtable]$SharedState,[string]$Path)
    if($SharedState.LogCleanupTranscript){throw 'Transcript cleanup already has an owner.'}
    if($SharedState.AppClosing -or $SharedState.ReloadUI){throw 'ECC is closing or reloading; transcript cleanup cannot start.'}
    if($SharedState.TranscriptMaintenance -and ($SharedState.TranscriptMaintenance.Busy -or $SharedState.TranscriptMaintenance.Paused)){throw 'Transcript rotation or recovery is still owned.'}
    $slot=@{Path=$Path;Paused=$false;Released=$false;Thread=[Threading.Thread]::CurrentThread.ManagedThreadId;Runspace=[runspace]::DefaultRunspace.InstanceId;Error='';Capture=$SharedState.ConsoleTranscriptCapture}
    $SharedState.LogCleanupTranscript=$slot
    try{
        if(-not [string]::IsNullOrWhiteSpace($Path)){
            if(-not [IO.Path]::IsPathRooted($Path)){throw 'Transcript cleanup requires an absolute path.'}
            $started=[datetime]::UtcNow;$watch=[Diagnostics.Stopwatch]::StartNew()
            try{Stop-Transcript -ErrorAction Stop|Out-Null}
            catch{if($slot.Capture){Set-EccTranscriptCaptureOutcome $slot.Capture pause failed $started $watch.Elapsed.TotalMilliseconds stop_failed other $SharedState};throw}
            $slot.Paused=$true
            if($slot.Capture){Set-EccTranscriptCaptureOutcome $slot.Capture pause returned $started $watch.Elapsed.TotalMilliseconds -SharedState $SharedState}
        }
        return $slot
    }catch{$SharedState.LogCleanupTranscript=$null;throw}
}
function Resume-EccTranscriptAfterLogCleanup {
    param([hashtable]$SharedState,[hashtable]$Slot)
    if($Slot.Released){return $true}
    if(-not [object]::ReferenceEquals($SharedState.LogCleanupTranscript,$Slot)){throw 'This caller does not own transcript cleanup.'}
    if($Slot.Thread -ne [Threading.Thread]::CurrentThread.ManagedThreadId -or $Slot.Runspace -ne [runspace]::DefaultRunspace.InstanceId){throw 'Transcript cleanup must resume in its owning UI runspace.'}
    try{
        if($Slot.Paused){Resume-EccConsoleTranscript $Slot -SharedState $SharedState}
        $Slot.Released=$true;$Slot.Error='';$SharedState.LogCleanupTranscript=$null
        return $true
    }catch{$Slot.Error=$_.Exception.Message;throw ('Transcript resume failed; ownership retained: '+$Slot.Error)}
}
function Start-EccTranscriptMaintenance {
    param([hashtable]$SharedState,[Windows.Forms.Form]$Owner,[string]$Path,[long]$MaxBytes=100MB)
    if([string]::IsNullOrWhiteSpace($Path) -or $SharedState.AppClosing -or $SharedState.ReloadUI -or $SharedState.LogCleanupTranscript){return}
    $slot=$SharedState.TranscriptMaintenance
    if($slot -and $slot.Busy){return}
    if($slot -and $slot.Paused){
        try{Resume-EccConsoleTranscript $slot -SharedState $SharedState;$slot.Error=''}catch{$slot.Error=$_.Exception.Message;Write-EccTranscriptError $SharedState ('Console transcript resume failed: '+$slot.Error);return}
    }
    $slot=@{Busy=$true;Paused=$false;Path=$Path;Error='';Capture=$SharedState.ConsoleTranscriptCapture};$SharedState.TranscriptMaintenance=$slot
    $resume=Get-Command Resume-EccConsoleTranscript
    $submit=Get-Command Start-EccOperation
    $log=Get-Command Write-EccTranscriptError
    # Deferred delegates run in a dynamic module. Capture this command rather
    # than resolving a newly imported helper by name inside GetNewClosure().
    $captureOutcome=Get-Command Set-EccTranscriptCaptureOutcome
    $module=Join-Path $PSScriptRoot Transcript.psm1
    $archiveComplete={param($record,$data)
        try{
            if($record.State -eq 'Succeeded'){$SharedState.ConsoleTranscriptLastArchive=$data.Archive;$SharedState.ConsoleTranscriptLastRotationAt=Get-Date}
            else{$slot.Error=$record.Message}
            & $resume $slot -SharedState $SharedState
        }catch{$slot.Error=$_.Exception.Message;throw}finally{$slot.Busy=$false}
    }.GetNewClosure()
    $discard={param($record)$slot.Busy=$false}.GetNewClosure()
    $complete={param($record,$data)
        $submitted=$false
        try{
            if($record.State -ne 'Succeeded'){$slot.Error=$record.Message;return}
            if(-not $data.Rotate -or $SharedState.AppClosing -or $SharedState.ReloadUI){return}
            $started=[datetime]::UtcNow;$watch=[Diagnostics.Stopwatch]::StartNew()
            try{Stop-Transcript -ErrorAction Stop|Out-Null}
            catch{if($slot.Capture){& $captureOutcome $slot.Capture pause failed $started $watch.Elapsed.TotalMilliseconds stop_failed other $SharedState};throw}
            $slot.Paused=$true
            if($slot.Capture){& $captureOutcome $slot.Capture pause returned $started $watch.Elapsed.TotalMilliseconds -SharedState $SharedState}
            $admission=& $submit -Name 'Archive console transcript' -ResourceKey console-transcript -Owner $Owner -OnCompleted $archiveComplete -OnDiscarded $discard -Arguments @{Module=$module;Path=$Path;Archive=$data.Archive} -Worker {
                param($Operation,$Arguments)
                try{$Operation.Report('Archiving console transcript');Import-Module $Arguments.Module -ErrorAction Stop;Move-EccTranscriptArchive $Arguments.Path $Arguments.Archive}finally{$Arguments.Clear()}
            }
            if(-not $admission.Accepted){throw $admission.Reason}
            $submitted=$true
        }catch{
            $slot.Error=$_.Exception.Message
            if($slot.Paused){try{& $resume $slot -SharedState $SharedState}catch{$slot.Error+='; resume failed: '+$_.Exception.Message}}
            throw $slot.Error
        }finally{if(-not $submitted){$slot.Busy=$false}}
    }.GetNewClosure()
    try{
        $admission=Start-EccOperation -Name 'Inspect console transcript' -DebugOnlyLog -ResourceKey console-transcript -Owner $Owner -OnCompleted $complete -OnDiscarded $discard -Arguments @{Module=$module;Path=$Path;MaxBytes=$MaxBytes} -Worker {
            param($Operation,$Arguments)
            try{$Operation.Report('Inspecting console transcript');Import-Module $Arguments.Module -ErrorAction Stop;Get-EccTranscriptPlan $Arguments.Path $Arguments.MaxBytes}finally{$Arguments.Clear()}
        }
        if(-not $admission.Accepted){throw $admission.Reason}
    }catch{$slot.Busy=$false;$slot.Error=$_.Exception.Message;& $log $SharedState ('Transcript maintenance could not start: '+$slot.Error)}
}
Export-ModuleMember -Function Get-EccTranscriptPlan,Move-EccTranscriptArchive,Start-EccTranscriptMaintenance,Suspend-EccTranscriptForLogCleanup,Resume-EccTranscriptAfterLogCleanup

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.Transcript' $script:eccImportClock $false}
