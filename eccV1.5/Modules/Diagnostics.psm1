$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
# Diagnostics are opt-in through a separate file; ordinary ECC settings stay intact.
Import-Module (Join-Path $PSScriptRoot 'Operations.psm1')
if (-not ('Ecc.Diagnostics' -as [type])) {
    Add-Type -LiteralPath (Join-Path $PSScriptRoot 'Diagnostics.cs') -ReferencedAssemblies @('System.Windows.Forms','System.Web.Extensions','System.Core',[System.Management.Automation.PSObject].Assembly.Location) -ErrorAction Stop
}

function Start-EccDiagnostics {
    param([string]$Root)
    $path = Join-Path $Root 'Config\Diagnostics.json'
    try {
        $config = if(Test-Path -LiteralPath $path){Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json}else{[pscustomobject]@{Enabled=$false;SampleIntervalMs=2000;MaxFileMB=64;MaxSegments=16}}
        # REC has an explicit preference; human Debug settings never replace it.
        # Missing preferences stay off. Reading once also avoids mixing revisions
        # of the enable flag and retention limits during startup.
        if($config -isnot [pscustomobject] -or ($config.PSObject.Properties['Enabled'] -and $config.Enabled -isnot [bool])){throw 'Recorder preference must contain a boolean Enabled value.'}
        if ($config.Enabled -ne $true) { return }
        $multiDay=$config.MultiDayBudget -is [bool] -and $config.MultiDayBudget
        [Ecc.Diagnostics]::AssertPortableWrite((Split-Path -Parent $PSScriptRoot),(Join-Path $Root 'Logs\Diagnostics'))
        $logPath = [Ecc.Diagnostics]::StartWithArchive((Join-Path $Root 'Logs\Diagnostics'), [int]$config.SampleIntervalMs, [int]$config.MaxFileMB, [int]$config.MaxSegments,$multiDay)
        # A returned recorder start is functional state. Optional metadata/host
        # publication cannot relabel that active recording as a failed start.
        try{[Ecc.Diagnostics]::HostInfo($Root, $PSVersionTable.PSVersion.ToString())}catch{}
        try{Write-Host '[INFO][Recorder] ECC diagnostic recording started on its recorder thread. Human Debug logging is controlled separately.' -ForegroundColor Cyan}catch{}
    } catch {
        try{[Ecc.Diagnostics]::CaptureStartFailure($_.Exception.GetBaseException())}catch{}
        try{Write-Host '[WARN][Recorder] ECC could not confirm diagnostic recording startup. Check storage access and prior files in Logs/Diagnostics and its Archive folder before retrying.' -ForegroundColor Yellow}catch{}
    }
}

function Stop-EccDiagnostics { [Ecc.Diagnostics]::Stop() }
function Export-EccDiagnosticRecording {
    param([string]$Root,[string]$Destination,[Windows.Forms.Control]$Owner,[Windows.Forms.Label]$Status,[switch]$Sanitized)
    $app=Split-Path -Parent $PSScriptRoot
    if([IO.Path]::GetFullPath($Root).TrimEnd('\') -ine $app.TrimEnd('\')){throw 'Use the current portable ECC recorder.'}
    [Ecc.Diagnostics]::AssertPortableWrite($app,(Join-Path $Root 'Logs\Diagnostics'))
    [Ecc.Diagnostics]::AssertPortableWrite($app,$Destination)
    # Keep the existing byte-copy API for private archives. Sharing requires
    # a separate projection and never falls back to an original on failure.
    $mode=if($Sanitized){'summary'}else{'original'}
    $name=if($Sanitized){'Save REC summary'}else{'Save REC export'}
    $done={param($record,$data)
        if($Status -and !$Status.IsDisposed){
            if($record.State -eq 'Succeeded'){
                $Status.Text=if($mode -eq 'summary'){'Sanitized REC summary saved. Review the coverage and omissions before sharing.'}else{'Private REC export saved. Verify the copy. The next session automatically archives the originals.'}
            }else{
                $Status.Text='REC export failed. Stop REC, verify storage and destination access, and keep any .partial folder private.'
            }
        }
    }.GetNewClosure()
    $admission=Start-EccOperation -Name $name -ResourceKey diagnostics-setting -Owner $Owner -OnCompleted $done -Arguments @{Module=(Join-Path $PSScriptRoot Diagnostics.psm1);Root=$Root;Destination=$Destination;Mode=$mode} -Worker {
        param($Operation,$Arguments)
        try{
            $Operation.Report('Verifying stopped REC storage')
            Import-Module $Arguments.Module -ErrorAction Stop
            $storage=Join-Path $Arguments.Root Logs/Diagnostics
            $destination=$Arguments.Destination
            if([string]::IsNullOrWhiteSpace($destination)){throw 'Missing export destination'}
            if($Arguments.Mode -ceq 'summary'){
                $progress=[Action[long,long]]{param($completed,$total)$Operation.Report('Building sanitized REC summary',$completed,$total)}
                $null=[Ecc.Diagnostics]::ExportSanitizedCapture($storage,$destination,$progress)
                return @{Success=$true;Message='Sanitized REC summary saved. Review coverage and omissions before sharing.'}
            }
            if($Arguments.Mode -cne 'original'){throw 'Unknown REC export mode'}
            $progress=[Action[long,long]]{param($completed,$total)$Operation.Report('Copying private REC originals',$completed,$total)}
            $null=[Ecc.Diagnostics]::ExportCapture($storage,$destination,$progress)
            @{Success=$true;Message='REC export saved. The original capture is private.'}
        }catch{
            # File exceptions and picker paths can include account names or
            # pasted secrets. Only a fixed message may enter operation history.
            @{Success=$false;Message='REC export failed. Stop REC and verify capture storage and destination access. Keep .partial folders private.'}
        }finally{$Arguments.Clear()}
    }
    if(-not $admission.Accepted){throw 'REC export could not start. Check for another active recorder operation.'}
    return $admission
}

function Sync-EccDebugModeSettings {
    param([hashtable]$Settings)
    if($Settings.ContainsKey('DebugMode')){
        if($Settings.DebugMode -isnot [bool]){throw 'Debug mode must be a boolean.'}
        $Settings.EnableDebugLogging=$Settings.DebugMode
        $Settings.EnablePerformanceDebugMode=$Settings.DebugMode
    }
}

function Save-EccLongRunRecorderPreset {
    param([string]$Root,[switch]$MultiDay)
    $path=Join-Path $Root 'Config/Diagnostics.json'
    $config=if(Test-Path -LiteralPath $path){Get-Content -LiteralPath $path -Raw -Encoding UTF8 -ErrorAction Stop|ConvertFrom-Json -ErrorAction Stop}else{[pscustomobject]@{Enabled=$false;SampleIntervalMs=2000}}
    if($config -isnot [pscustomobject]){throw 'Recorder settings must be a JSON object.'}
    $config|Add-Member -NotePropertyName MaxFileMB -NotePropertyValue $(if($MultiDay){128}else{64}) -Force
    $config|Add-Member -NotePropertyName MaxSegments -NotePropertyValue $(if($MultiDay){32}else{16}) -Force
    $config|Add-Member -NotePropertyName MultiDayBudget -NotePropertyValue ([bool]$MultiDay) -Force
    [Ecc.Diagnostics]::AssertPortableWrite((Split-Path -Parent $PSScriptRoot),$path)
    [void][IO.Directory]::CreateDirectory((Split-Path $path))
    $config|ConvertTo-Json -Depth 10|Set-Content -LiteralPath $path -Encoding UTF8 -ErrorAction Stop
}
function Set-EccLongRunRecorderPreset {
    param([string]$Root,[Windows.Forms.Control]$Owner,[Windows.Forms.Label]$Status,[switch]$MultiDay,[Windows.Forms.Label]$StorageStatus)
    $done={param($record,$data)
        if($Status.IsDisposed){return}
        if($record.State -ne 'Succeeded'){$Status.Text='REC retention failed: '+$record.Message;return}
        $Status.Text=$data.Message
        if($StorageStatus -and !$StorageStatus.IsDisposed){
            $next="Next cap $($data.Budget) MiB"
            if($StorageStatus.Text -match 'Next cap \d+ MiB'){
                $StorageStatus.Text=$StorageStatus.Text -replace 'Next cap \d+ MiB',$next
            }else{
                $StorageStatus.Text="$next. Duration varies. Prior sessions move to the Archive subfolder. Folder: $(Join-Path $Root Logs/Diagnostics)"
            }
        }
    }.GetNewClosure()
    Start-EccOperation -Name 'Set long-test REC retention' -ResourceKey diagnostics-setting -Owner $Owner -OnCompleted $done -Arguments @{Module=(Join-Path $PSScriptRoot Diagnostics.psm1);Root=$Root;MultiDay=[bool]$MultiDay} -Worker {
        param($Operation,$Arguments)
        Import-Module $Arguments.Module -ErrorAction Stop
        Save-EccLongRunRecorderPreset $Arguments.Root -MultiDay:$Arguments.MultiDay
        $size=if($Arguments.MultiDay){4}else{1}
        @{Success=$true;Budget=1024*$size;Message="Next REC session up to $size GiB. Current recording unchanged."}
    }
}

function Get-EccDiagnosticRecordingPreference {
    param([string]$Root)
    $path=Join-Path $Root 'Config/Diagnostics.json'
    if(-not (Test-Path -LiteralPath $path -ErrorAction Stop)){return $false}
    $config=Get-Content -LiteralPath $path -Raw -Encoding UTF8 -ErrorAction Stop|ConvertFrom-Json -ErrorAction Stop
    if($config -isnot [pscustomobject] -or ($config.PSObject.Properties['Enabled'] -and $config.Enabled -isnot [bool])){throw 'Recorder preference must be a JSON object with a boolean Enabled value.'}
    return ($config.Enabled -eq $true)
}
function Save-EccDiagnosticRecordingPreference {
    param([string]$Root,[bool]$Enabled)
    $path=Join-Path $Root 'Config/Diagnostics.json'
    $config=if(Test-Path -LiteralPath $path){Get-Content -LiteralPath $path -Raw -Encoding UTF8 -ErrorAction Stop|ConvertFrom-Json -ErrorAction Stop}else{[pscustomobject]@{SampleIntervalMs=2000;MaxFileMB=64;MaxSegments=16}}
    $config|Add-Member -NotePropertyName Enabled -NotePropertyValue $Enabled -Force
    [Ecc.Diagnostics]::AssertPortableWrite((Split-Path -Parent $PSScriptRoot),$path)
    [void][IO.Directory]::CreateDirectory((Split-Path -Parent $path))
    $config|ConvertTo-Json -Depth 10|Set-Content -LiteralPath $path -Encoding UTF8 -ErrorAction Stop
}
function Initialize-EccDiagnosticRecordingPreference {
    param([string]$Root,[Windows.Forms.CheckBox]$Toggle,[Windows.Forms.Label]$Status,[Windows.Forms.Button]$Retry,[hashtable]$DebugSettings,[Windows.Forms.Label]$StorageStatus)
    if($Toggle.IsDisposed){return}
    if($Toggle.Tag -and $Toggle.Tag.Busy){return}
    $slot=@{Busy=$true;Loaded=$false;Persisted=$false;Status=$Status;Retry=$Retry}
    $Toggle.Tag=$slot;$Toggle.Enabled=$false
    $Status.Text='Loading recorder preference...';$Retry.Enabled=$false
    $complete={param($record,$data)
        if($Toggle.IsDisposed -or -not [object]::ReferenceEquals($Toggle.Tag,$slot)){return}
        $slot.Busy=$false
        if($StorageStatus -and -not $StorageStatus.IsDisposed){$StorageStatus.Text=if($data.StorageSummary){$data.StorageSummary}else{'REC storage summary unavailable.'}}
        if($record.State -eq 'Succeeded'){
            $slot.Loaded=$true;$slot.Persisted=[bool]$data.Enabled
            $Toggle.Checked=$slot.Persisted;$Toggle.Enabled=$true
            if(-not $Status.IsDisposed){$Status.Text=if(-not [Ecc.Diagnostics]::Enabled -and [Ecc.Diagnostics]::Failure){'REC stopped: '+[Ecc.Diagnostics]::Failure+' Save Settings to start a new session.'}else{'Save Settings to apply recorder changes.'}}
            if($null -ne $DebugSettings){
                $debug=[bool]$DebugSettings.EnableDebugLogging;$perf=[bool]$DebugSettings.EnablePerformanceDebugMode
                $mixed=($debug -ne $perf -or $debug -ne $slot.Persisted)
                if($DebugSettings.ContainsKey('DebugMode')){$mixed=$mixed -or ([bool]$DebugSettings.DebugMode -ne $debug)}
                if($mixed){$Toggle.CheckState='Indeterminate';$Status.Text='Debug components differ. Choose on or off, then Save Settings to synchronize them.'}
                else{$Toggle.Checked=$debug;$Status.Text=if($debug -and -not [Ecc.Diagnostics]::Enabled){'Debug mode partial: REC is stopped. Save Settings to retry.'}else{'Save Settings to apply Debug mode without restarting ECC or servers.'}}
            }
            # Saved Debug/REC preferences are not active recording or coverage.
            # Preserve a runtime stop/refusal reason after the legacy preference
            # feedback above; a selected checkbox cannot erase a budget stop.
            if(-not $Status.IsDisposed -and -not [Ecc.Diagnostics]::Enabled -and [Ecc.Diagnostics]::Failure){$Status.Text='REC inactive at last status check: '+[Ecc.Diagnostics]::Failure+' New timing/sample coverage was not active at this check. Preserve existing evidence before starting another session.'}
            if(-not $Retry.IsDisposed){$Retry.Enabled=$false}
        }else{
            if(-not $Status.IsDisposed){$Status.Text='Recorder preference failed: '+$record.Message}
            if(-not $Retry.IsDisposed){$Retry.Enabled=$true}
        }
    }.GetNewClosure()
    try{
        $admission=Start-EccOperation -Name 'Load recorder preference' -ResourceKey diagnostics-setting -Owner $Toggle -OnCompleted $complete -Arguments @{Module=(Join-Path $PSScriptRoot Diagnostics.psm1);Root=$Root} -Worker {
            param($Operation,$Arguments)
            try{
                $Operation.Report('Reading recorder preference')
                Import-Module $Arguments.Module -ErrorAction Stop
                $enabled=Get-EccDiagnosticRecordingPreference $Arguments.Root
                $summary=try{
                    $directory=Join-Path $Arguments.Root Logs/Diagnostics
                    $configPath=Join-Path $Arguments.Root Config/Diagnostics.json
                    $config=if(Test-Path -LiteralPath $configPath){Get-Content -LiteralPath $configPath -Raw|ConvertFrom-Json}else{[pscustomobject]@{MaxFileMB=64;MaxSegments=16}}
                    $multiDay=$config.MultiDayBudget -is [bool] -and $config.MultiDayBudget
                    $budget=[Math]::Max(1,[Math]::Min(128,[int]$config.MaxFileMB))*[Ecc.Diagnostics]::SegmentLimit([int]$config.MaxSegments,$multiDay)
                    $session=[Ecc.Diagnostics]::ActiveCaptureSummary($directory)
                    if(!$session){
                        $bytes=[Ecc.Diagnostics]::StoredCaptureBytes($directory)
                        $state=if(-not [Ecc.Diagnostics]::IsStopped){'finishing'}else{'inactive'}
                        $session='REC {0} at last check, {1:N1} MiB retained.' -f $state,($bytes/1MB)
                    }
                    "$session`r`nNext cap $budget MiB. Duration varies. Prior sessions move to Archive.`r`nFolder: $directory"
                }catch{'REC storage summary unavailable; verify storage ownership/access before starting a new session.'}
                @{Success=$true;Enabled=$enabled;StorageSummary=$summary;Message='Recorder preference loaded.'}
            }finally{$Arguments.Clear()}
        }
        if(-not $admission.Accepted){throw $admission.Reason}
    }catch{
        $slot.Busy=$false;$Status.Text='Recorder preference failed: '+$_.Exception.Message;$Retry.Enabled=$true
    }
}
function Set-EccDiagnosticRecording {
    param([string]$Root,[bool]$Enabled,[Windows.Forms.Form]$Owner,[Windows.Forms.CheckBox]$Toggle)
    if($Toggle -and -not $Toggle.IsDisposed){$Toggle.Enabled=$false}
    if($Toggle -and $Toggle.Tag -is [hashtable] -and $Toggle.Tag.ContainsKey('Loaded')){$Toggle.Tag.Busy=$true}
    $worker={param($Operation,$Arguments)
        $Operation.Report('Applying diagnostic recorder setting')
        Import-Module (Join-Path $Arguments.ModulesDir 'Diagnostics.psm1')
        Save-EccDiagnosticRecordingPreference -Root $Arguments.Root -Enabled $Arguments.Enabled
        if($Arguments.Enabled){Start-EccDiagnostics -Root $Arguments.Root;if(-not [Ecc.Diagnostics]::Enabled){throw [Ecc.Diagnostics]::Failure}}
        else{Stop-EccDiagnostics}
        @{Success=$true;Message=$(if($Arguments.Enabled){'Diagnostic recording is on.'}else{'Diagnostic recording is off.'})}
    }
    $complete={param($snapshot,$data)
        if($Toggle -and -not $Toggle.IsDisposed){
            $slot=$Toggle.Tag
            if($slot -is [hashtable] -and $slot.ContainsKey('Loaded')){
                $slot.Busy=$false;$slot.Loaded=($snapshot.State -eq 'Succeeded')
                $Toggle.Enabled=$slot.Loaded
                if($slot.Loaded){$slot.Persisted=$Enabled}
                if($slot.Status -and -not $slot.Status.IsDisposed){$slot.Status.Text=if($slot.Loaded){$snapshot.Message}else{'Debug mode partial: REC change failed: '+$snapshot.Message}}
                if($slot.Retry -and -not $slot.Retry.IsDisposed){$slot.Retry.Enabled=-not $slot.Loaded}
            }else{$Toggle.Enabled=$true}
        }
        if([Ecc.Diagnostics]::Enabled){[Ecc.Diagnostics]::AttachUi($Owner)}else{[Ecc.Diagnostics]::StopUiPulse()}
    }.GetNewClosure()
    try{
        $admission=Start-EccOperation -Name 'Diagnostic recorder setting' -ResourceKey diagnostics-setting -Worker $worker -Arguments @{ModulesDir=$PSScriptRoot;Root=$Root;Enabled=$Enabled} -Owner $Owner -OnCompleted $complete
        if(-not $admission.Accepted){throw $admission.Reason}
    }catch{
        if($Toggle -and -not $Toggle.IsDisposed){$Toggle.Enabled=$true}
        if($Toggle -and $Toggle.Tag -is [hashtable] -and $Toggle.Tag.ContainsKey('Loaded')){
            $Toggle.Tag.Busy=$false;$Toggle.Enabled=$Toggle.Tag.Loaded
            if($Toggle.Tag.Status -and -not $Toggle.Tag.Status.IsDisposed){$Toggle.Tag.Status.Text='Recorder change could not start: '+$_.Exception.Message}
        }
        throw
    }
}

Export-ModuleMember -Function Start-EccDiagnostics,Stop-EccDiagnostics,Get-EccDiagnosticRecordingPreference,Save-EccDiagnosticRecordingPreference,Initialize-EccDiagnosticRecordingPreference,Set-EccDiagnosticRecording,Save-EccLongRunRecorderPreset,Set-EccLongRunRecorderPreset,Sync-EccDebugModeSettings,Export-EccDiagnosticRecording

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.Diagnostics' $script:eccImportClock $false}
