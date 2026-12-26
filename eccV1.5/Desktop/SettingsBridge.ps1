[CmdletBinding()]
param([Parameter(Mandatory)][string]$Root)
# A single desktop request. Keep Discord tokens, webhooks, unknown keys and
# filenames in the existing store. Only explicitly approved settings cross the bridge.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1"
$eccWorkerClock=[Diagnostics.Stopwatch]::StartNew()
$eccSetupMs=$null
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
}
$choices=@{
    Theme=@('ECC Original','Neon Black','Inferno','Discord','TeamSpeak','Mumble','Codex Dark')
    DesktopStartup=@('Dashboard','Performance','Profiles','Operations','Discord','AI Agents','Settings')
    DesktopProcessPriority=@('Default','Normal','Idle','Below normal','Above normal','High')
}
$limits=@{PollIntervalSeconds=2147483647;AutoSaveIntervalMinutes=2147483647}
function Test-SettingValue($key,$value){
    if($choices.ContainsKey($key)){return ($value -is [string] -and $choices[$key] -ccontains $value)}
    if($limits.ContainsKey($key)){return (($value -is [int] -or $value -is [long]) -and $value -ge 1 -and $value -le $limits[$key])}
    if($key -eq 'ScheduledRestartHours'){
        return (($value -is [decimal] -or $value -is [double] -or $value -is [int] -or $value -is [long]) -and $value -ge 0 -and $value -le 35791394 -and ($value -eq 0 -or $value -ge (1.0/3600)))
    }
    return ($defaults[$key] -is [bool] -and $value -is [bool])
}
function Get-Revision {
    if(![IO.File]::Exists($path)){return 'new'}
    if([IO.FileInfo]::new($path).Length -gt 2097152){Refuse 'Settings file is too large. Check Config before continuing.'}
    $hash=[Security.Cryptography.SHA256]::Create()
    try{return [Convert]::ToBase64String($hash.ComputeHash([IO.File]::ReadAllBytes($path)))}
    finally{$hash.Dispose()}
}
function Read-Settings {
    $result=@{}
    if([IO.File]::Exists($path)){
        $parsed=ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($path))
        if($parsed -isnot [pscustomobject]){Refuse 'Settings must be a JSON object. Check Config before continuing.'}
        foreach($entry in $parsed.PSObject.Properties){$result[$entry.Name]=$entry.Value}
    }
    return $result
}
function Get-PublicValues([hashtable]$source){
    $view=$defaults.Clone()
    foreach($key in $defaults.Keys){
        if($source.ContainsKey($key) -and (Test-SettingValue $key $source[$key])){$view[$key]=$source[$key]}
        elseif($source.ContainsKey($key) -and $key -in 'PollIntervalSeconds','AutoSaveIntervalMinutes','ScheduledRestartHours','AutoSaveEnabled','ScheduledRestartEnabled'){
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
    if($view.ScheduledRestartEnabled -and !$view.ScheduledRestartHours){Refuse 'Set a positive ScheduledRestartHours value in Config/Settings.json or disable scheduled restarts.'}
    return $view
}
function Invoke-SettingsRequest {
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $revision=Get-Revision
    $source=Read-Settings
    $values=Get-PublicValues $source
    if($request.op -ceq 'Save'){
        if($request.revision -isnot [string] -or $request.revision -cne $revision){
            Refuse 'Settings changed since this page opened. Reload settings and reapply your changes.'
        }
        if($request.values -isnot [pscustomobject]){Refuse 'Provide a settings object.'}
        foreach($entry in $request.values.PSObject.Properties){
            $key=$entry.Name
            if($defaults.Keys -cnotcontains $key -or !(Test-SettingValue $key $entry.Value)){
                Refuse 'Check the setting name, selection and numeric limits.'
            }
            $values[$key]=$entry.Value
            if($key -ceq 'Theme'){
                if(!$source.ContainsKey('DesktopThemes')){$source.DesktopThemes=[pscustomobject]@{}}
                if($source.DesktopThemes -isnot [pscustomobject]){Refuse 'Check DesktopThemes in Config/Settings.json before saving a palette.'}
                $source.DesktopThemes | Add-Member -NotePropertyName $accountId -NotePropertyValue $entry.Value -Force
            }else{$source[$key]=$entry.Value}
        }
        if($values.ScheduledRestartEnabled -and $values.ScheduledRestartHours -le 0){
            Refuse 'Choose a restart interval greater than zero before enabling scheduled restarts.'
        }
        if($request.values.PSObject.Properties['DebugMode']){
            Sync-EccDebugModeSettings -Settings $source
        }
        # Use the same temporary file, atomic replacement and cleanup as classic ECC.
        $operation=[pscustomobject]@{}
        $operation|Add-Member -MemberType ScriptMethod -Name Report -Value {param($message,$step,$total)}
        if((Get-Revision) -cne $revision){Refuse 'The file changed while preparing this update. Reload settings.'}
        $written=Write-EccSettingsFile -Path $path -Settings $source -Operation $operation
        if(!$written.Saved){Refuse 'Could not confirm the settings write. Reload before retrying.'}
        $revision=Get-Revision
        $readback=Get-PublicValues (Read-Settings)
        foreach($key in $defaults.Keys){
            if($readback[$key] -cne $values[$key]){Refuse 'Settings readback differed. Reload before retrying.'}
        }
        $values=$readback
    }
    if((Get-Revision) -cne $revision){Refuse 'Settings changed during the read. Reload settings.'}
    return @{values=$values;defaults=$defaults;revision=$revision}

    }catch{$eccFailed=$true;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-SettingsRequest' $eccSpan $eccFailed}
    }
}
try{
    $request=ConvertFrom-Json -InputObject ([Console]::In.ReadToEnd())
    if($request.op -cnotin 'Get','Save'){Refuse 'Unknown settings request.'}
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
        try{$held=$lock.WaitOne(5000)}catch [Threading.AbandonedMutexException]{$held=$true}
        if(!$held){Refuse 'Another desktop is saving. Reload settings before retrying.'}
    $eccSetupMs=$eccWorkerClock.Elapsed.TotalMilliseconds
        $response=@{ok=$true;result=(Invoke-SettingsRequest)}
    }finally{if($held){$lock.ReleaseMutex()};$lock.Dispose()}
}catch{
    $failure=$_.Exception.GetBaseException()
    $reason=if($failure -is [IO.InvalidDataException]){$failure.Message}else{'Could not read or save settings. Check the Config folder permissions and Settings.json format.'}
    $response=@{ok=$false;error=$reason}
}
$response.work=$script:eccWork
$response.workerMs=$eccWorkerClock.Elapsed.TotalMilliseconds
$response.setupMs=$eccSetupMs
[Console]::WriteLine(($response|ConvertTo-Json -Depth 6 -Compress))
