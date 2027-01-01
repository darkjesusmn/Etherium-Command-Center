[CmdletBinding()]
param([Parameter(Mandatory)][string]$Root)
# A single desktop request. Keep Discord tokens, webhooks, unknown keys and
# filenames in the existing store. Only explicitly approved settings cross the bridge.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1" -PortableRoot $Root
$eccWorkerClock=[Diagnostics.Stopwatch]::StartNew()
$eccSetupMs=$null
# The host writes the journal. This worker returns only fixed stage names and
# reason codes so a parser exception cannot put a private setting in the logs.
$script:settingsStage='setup'
$script:settingsReason=$null
$script:settingsField=$null
$script:settingsWaitMs=0
$WarningPreference='SilentlyContinue'
$InformationPreference='SilentlyContinue'
[Console]::InputEncoding=[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
. (Join-Path $PSScriptRoot 'LocalGuards.ps1')
# Match the startup snapshot in Launch.ps1. DesktopRecording is deliberately
# independent of the classic recorder preference in Config/Diagnostics.json.
$defaults=@{
    Theme='ECC Original'; PollIntervalSeconds=2; DebugMode=$false
    AutoSaveEnabled=$false; AutoSaveIntervalMinutes=30
    ScheduledRestartEnabled=$false; ScheduledRestartHours=0
    DesktopStartup='Dashboard'; DesktopMaximized=$true
    DesktopReduceMotion=$false; DesktopLogsCollapsed=$false
    DesktopAiMonitoring=$true; DesktopProcessPriority='Default'
    DesktopNotifyFailures=$true; DesktopRecording=$false; DesktopMultiDayBudget=$false
    DesktopDownloadFolder=''; DesktopDisabledFolder=''
}
$choices=@{
    Theme=@('ECC Original','Neon Black','Inferno','Discord','TeamSpeak','Mumble','Codex Dark')
    DesktopStartup=@('Dashboard','Performance','Profiles','Operations','Discord','AI Agents','Settings')
    DesktopProcessPriority=@('Default','Normal','Idle','Below normal','Above normal','High')
}
$limits=@{PollIntervalSeconds=2147483647;AutoSaveIntervalMinutes=2147483647}
function Test-SettingValue($key,$value){
    # Keep an offline drive visible so the operator can correct or clear it.
    if($key -cin 'DesktopDownloadFolder','DesktopDisabledFolder'){return ($value -is [string])}
    if($choices.ContainsKey($key)){return ($value -is [string] -and $choices[$key] -ccontains $value)}
    if($limits.ContainsKey($key)){return (($value -is [int] -or $value -is [long]) -and $value -ge 1 -and $value -le $limits[$key])}
    if($key -eq 'ScheduledRestartHours'){
        return (($value -is [decimal] -or $value -is [double] -or $value -is [int] -or $value -is [long]) -and $value -ge 0 -and $value -le 35791394 -and ($value -eq 0 -or $value -ge (1.0/3600)))
    }
    return ($defaults[$key] -is [bool] -and $value -is [bool])
}
function Test-SettingsFile {
    # File.Exists also returns false when Windows refuses access. Only a
    # genuinely absent settings file is a reason to load first-run defaults.
    try{
        $attributes=[IO.File]::GetAttributes($path)
    }catch [IO.FileNotFoundException],[IO.DirectoryNotFoundException]{
        return $false
    }
    if($attributes -band ([IO.FileAttributes]::Directory -bor [IO.FileAttributes]::ReparsePoint)){
        $script:settingsReason='settings.path'
        Refuse 'Select a regular local Config/Settings.json file.'
    }
    return $true
}
function Get-Revision {
    # Treat a missing file as a fresh installation. A large existing file is
    # never a fresh install, even when the user only wants to change one option.
    if(!(Test-SettingsFile)){return 'new'}
    if([IO.FileInfo]::new($path).Length -gt 2097152){$script:settingsReason='settings.tooLarge';Refuse 'Settings file is too large. Check Config before continuing.'}
    $hash=[Security.Cryptography.SHA256]::Create()
    try{return [Convert]::ToBase64String($hash.ComputeHash([IO.File]::ReadAllBytes($path)))}
    finally{$hash.Dispose()}
}
function Read-Settings {
    $result=@{}
    if(Test-SettingsFile){
        # Keep read failures separate from syntax errors. ConvertFrom-Json
        # sometimes quotes the invalid source in its exception text.
        $raw=[IO.File]::ReadAllText($path)
        try{$parsed=ConvertFrom-Json -InputObject $raw -ErrorAction Stop}
        catch{
            $script:settingsReason='settings.json'
            Refuse 'Settings must be a JSON object. Check Config before continuing.'
        }
        if($parsed -isnot [pscustomobject]){$script:settingsReason='settings.json';Refuse 'Settings must be a JSON object. Check Config before continuing.'}
        foreach($entry in $parsed.PSObject.Properties){$result[$entry.Name]=$entry.Value}
    }
    return $result
}
function Get-PublicValues([hashtable]$source){
    $view=$defaults.Clone()
    foreach($key in $defaults.Keys){
        if($source.ContainsKey($key) -and (Test-SettingValue $key $source[$key])){$view[$key]=$source[$key]}
        elseif($source.ContainsKey($key) -and $key -ceq 'DesktopDisabledFolder'){
            $script:settingsField=$key
            $script:settingsReason='settings.invalid'
            Refuse 'Check the saved disabled mods folder in Settings.json before continuing.'
        }
        elseif($source.ContainsKey($key) -and $key -in 'PollIntervalSeconds','AutoSaveIntervalMinutes','ScheduledRestartHours','AutoSaveEnabled','ScheduledRestartEnabled'){
            $script:settingsField=$key
            $script:settingsReason='settings.invalid'
            Refuse "Invalid $key in Config/Settings.json. Correct before running automation. Use positive whole seconds/minutes up to 2147483647, restart hours from one second to 35791394 hours (zero only when off), and boolean switches."
        }
    }
    # Legacy Theme remains the fallback for existing installations. Never
    # publish the Windows account map or accept an account from the web view.
    if($source.DesktopThemes -is [pscustomobject]){
        $personal=$source.DesktopThemes.PSObject.Properties[$accountId]
        if($personal -and (Test-SettingValue 'Theme' $personal.Value)){$view.Theme=$personal.Value}
    }
    if(!$source.ContainsKey('DebugMode')){$view.DebugMode=$source.EnableDebugLogging -is [bool] -and $source.EnableDebugLogging}
    if($view.ScheduledRestartEnabled -and !$view.ScheduledRestartHours){$script:settingsReason='settings.interval';Refuse 'Set a positive ScheduledRestartHours value in Config/Settings.json or disable scheduled restarts.'}
    return $view
}
function Invoke-SettingsRequest {
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    # The first revision belongs to the saved file. The draft must refer to
    # that exact revision before we even begin preparing a replacement.
    $script:settingsStage='read'
    $revision=Get-Revision
    $source=Read-Settings
    $values=Get-PublicValues $source
    if($request.op -cin 'ResolveDownloads','ResolveDisabledMods'){
        # Open only the current saved location, never a path from a web message.
        . (Join-Path $PSScriptRoot 'LocalGuards.ps1')
        $destination=if($request.op -ceq 'ResolveDownloads'){
            Assert-EccDownloadFolder -Root $Root -Path $values.DesktopDownloadFolder
        }else{
            Assert-EccDisabledFolder -Root $Root -Path $values.DesktopDisabledFolder -Previous $values.DesktopDisabledFolder
        }
        if((Get-Revision) -cne $revision){$script:settingsReason='settings.readRace';Refuse 'Settings changed during the read. Reload settings.'}
        return @{path=$destination}
    }
    if($request.op -ceq 'Save'){
        $script:settingsStage='validate'
        if($request.revision -isnot [string] -or $request.revision -cne $revision){
            $script:settingsReason='settings.conflict';Refuse 'Settings changed since this page opened. Reload settings and reapply your changes.'
        }
        if($request.values -isnot [pscustomobject]){$script:settingsReason='settings.invalid';Refuse 'Provide a settings object.'}
        $changedFolder=$null
        foreach($entry in $request.values.PSObject.Properties){
            $key=$entry.Name
            if($defaults.Keys -cnotcontains $key -or !(Test-SettingValue $key $entry.Value)){
                # Never echo a key invented by the caller.
                if($defaults.Keys -ccontains $key){$script:settingsField=$key}
                $script:settingsReason='settings.invalid';Refuse 'Check the setting name, selection and numeric limits.'
            }
            $value=$entry.Value
            if($key -cin 'DesktopDownloadFolder','DesktopDisabledFolder' -and $value -cne $values[$key]){
                $changedFolder=$key
                . (Join-Path $PSScriptRoot 'LocalGuards.ps1')
                try{
                    if($key -ceq 'DesktopDownloadFolder'){
                        $value=Assert-EccDownloadFolder -Root $Root -Path $value
                    }else{
                        if($values[$key] -and ![IO.Directory]::Exists($values[$key])){
                            Refuse 'Reconnect the disabled mods folder before changing it.'
                        }
                        $value=Assert-EccDisabledFolder -Root $Root -Path $value -Previous $values[$key]
                    }
                }
                catch [IO.InvalidDataException]{
                    $script:settingsField=$key
                    $script:settingsReason='settings.invalid'
                    throw
                }
            }
            $values[$key]=$value
            if($key -ceq 'Theme'){
                if(!$source.ContainsKey('DesktopThemes')){$source.DesktopThemes=[pscustomobject]@{}}
                if($source.DesktopThemes -isnot [pscustomobject]){$script:settingsReason='settings.palette';Refuse 'Check DesktopThemes in Config/Settings.json before saving a palette.'}
                $source.DesktopThemes | Add-Member -NotePropertyName $accountId -NotePropertyValue $entry.Value -Force
            }else{$source[$key]=$value}
        }
        # Compare the final draft, including changes submitted in one Save.
        if($changedFolder -and $values.DesktopDownloadFolder -and $values.DesktopDisabledFolder){
            $downloads=[IO.Path]::GetFullPath($values.DesktopDownloadFolder).TrimEnd('\')+'\'
            $library=[IO.Path]::GetFullPath($values.DesktopDisabledFolder).TrimEnd('\')+'\'
            if($downloads.StartsWith($library,[StringComparison]::OrdinalIgnoreCase) -or $library.StartsWith($downloads,[StringComparison]::OrdinalIgnoreCase)){
                $script:settingsField=$changedFolder
                $script:settingsReason='settings.invalid'
                Refuse 'Keep Downloads and Disabled mods in separate folders. Neither folder can contain the other.'
            }
        }
        if($values.ScheduledRestartEnabled -and $values.ScheduledRestartHours -le 0){
            $script:settingsReason='settings.interval';Refuse 'Choose a restart interval greater than zero before enabling scheduled restarts.'
        }
        if($request.values.PSObject.Properties['DebugMode']){
            Sync-EccDebugModeSettings -Settings $source
        }
        # Use the same temporary file, atomic replacement and cleanup as classic ECC.
        $operation=[pscustomobject]@{}
        $operation|Add-Member -MemberType ScriptMethod -Name Report -Value {param($message,$step,$total)}
        if((Get-Revision) -cne $revision){$script:settingsReason='settings.race';Refuse 'The file changed while preparing this update. Reload settings.'}
        # From here on a lost reply does not prove that the old file survived.
        $script:settingsStage='write'
        $written=Write-EccSettingsFile -Path $path -Settings $source -Operation $operation
        if(!$written.Saved){$script:settingsReason='settings.write';Refuse 'Could not confirm the settings write. Reload before retrying.'}
        $script:settingsStage='readback'
        $revision=Get-Revision
        $readback=Get-PublicValues (Read-Settings)
        foreach($key in $defaults.Keys){
            if($readback[$key] -cne $values[$key]){
                $script:settingsField=$key
                $script:settingsReason='settings.readback';Refuse 'Settings readback differed. Reload before retrying.'
            }
        }
        $values=$readback
    }
    if((Get-Revision) -cne $revision){$script:settingsReason='settings.readRace';Refuse 'Settings changed during the read. Reload settings.'}
    return @{values=$values;defaults=$defaults;revision=$revision}

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-SettingsRequest' $eccSpan $eccFailed}
    }
}
try{
    $request=ConvertFrom-Json -InputObject ([Console]::In.ReadToEnd())
    if($request.op -cnotin 'Get','Save','ResolveDownloads','ResolveDisabledMods'){$script:settingsReason='settings.invalid';Refuse 'Unknown settings request.'}
    $path=LocalPath ([IO.Path]::Combine($Root,'Config','Settings.json'))
    $modules=Join-Path (Split-Path $PSScriptRoot) 'Modules'
    [void][Reflection.Assembly]::LoadFrom((Join-Path $PSScriptRoot 'Host\bin\Portable\Ecc.ProfileTypes.dll'))
    $choices.Theme+=[Ecc.UiThemes]::Names
    $identity=[Security.Principal.WindowsIdentity]::GetCurrent()
    try{$accountId=$identity.User.Value}finally{$identity.Dispose()}
    if($request.op -ceq 'Save'){
        Import-Module (Join-Path $modules 'SettingsStore.psm1') -DisableNameChecking
        Import-Module (Join-Path $modules 'Diagnostics.psm1') -DisableNameChecking
    }
    # Serialize concurrent desktop instances for the same root. The revision
    # check still catches intervening edits from outside the desktop process.
    $hash=[Security.Cryptography.SHA256]::Create()
    try{$name='Local\EccSettings'+[BitConverter]::ToString($hash.ComputeHash([Text.Encoding]::UTF8.GetBytes($path.ToUpperInvariant())))}
    finally{$hash.Dispose()}
    $lock=[Threading.Mutex]::new($false,$name)
    $held=$false
    try{
        $script:settingsStage='lock'
        $lockClock=[Diagnostics.Stopwatch]::StartNew()
        try{$held=$lock.WaitOne(5000)}catch [Threading.AbandonedMutexException]{$held=$true}
        finally{$script:settingsWaitMs=$lockClock.Elapsed.TotalMilliseconds}
        if(!$held){$script:settingsReason='settings.busy';Refuse 'Another desktop is saving. Reload settings before retrying.'}
    $eccSetupMs=$eccWorkerClock.Elapsed.TotalMilliseconds
        $response=@{ok=$true;result=(Invoke-SettingsRequest)}
    }finally{if($held){$lock.ReleaseMutex()};$lock.Dispose()}
}catch{
    $failure=$_.Exception.GetBaseException()
    # Only an explicit refusal is safe for the existing caller. Filesystem
    # exceptions can contain absolute paths and account names.
    if(!$script:settingsReason){
        if($failure -is [UnauthorizedAccessException]){$script:settingsReason='settings.denied'}
        elseif($failure -is [IO.IOException] -and $failure -isnot [IO.InvalidDataException]){
            $script:settingsReason=if($script:settingsStage -eq 'write'){'settings.write'}else{'settings.io'}
        }
    }
    $reason=if($failure -is [IO.InvalidDataException]){$failure.Message}else{'Could not read or save settings. Check the Config folder permissions and Settings.json format.'}
    $response=@{ok=$false;error=$reason;reason=$script:settingsReason;field=$script:settingsField}
}
$response.stage=$script:settingsStage
$response.lockMs=$script:settingsWaitMs
$response.work=$script:eccWork
$response.workerMs=$eccWorkerClock.Elapsed.TotalMilliseconds
$response.setupMs=$eccSetupMs
[Console]::WriteLine(($response|ConvertTo-Json -Depth 6 -Compress))
