#requires -Version 5.1
# Shared validation for portable utilities and the offline update worker.
# The worker owns the installation lock during a transaction.
function Assert-EccBackupPath([string]$Path) {
    if ($Path -notmatch '^[a-z]:\\.' -or $Path.Substring(2) -match '[:/*?"<>|]|~[0-9]' -or
        ![string]::Equals([IO.Path]::GetFullPath($Path),$Path,[StringComparison]::OrdinalIgnoreCase)) { throw 'Expected canonical local paths.' }
    $part=$Path.Substring(0,3)
    foreach ($name in $Path.Substring(3).Split('\')) {
        if (!$name -or $name -match '[. ]$') { throw 'Ambiguous backup path.' }
        $part=[IO.Path]::Combine($part,$name)
        try { $attributes=[IO.File]::GetAttributes($part) }
        catch [IO.FileNotFoundException] { continue }
        catch [IO.DirectoryNotFoundException] { continue }
        if ($attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Linked backup paths are forbidden.' }
        if(!($attributes -band [IO.FileAttributes]::Directory)){
            if(![string]::Equals($part,$Path,[StringComparison]::OrdinalIgnoreCase) -or (Get-Item -Force -LiteralPath $part -ErrorAction Stop).LinkType){throw 'Linked or invalid portable file.'}
        }
    }
}

function Initialize-EccUpdateTemp([string]$Root) {
    # Recovery may be started directly, outside the host's environment.
    Assert-EccToolRoot $Root
    $path=[IO.Path]::Combine($Root,'Requirements','Temp')
    Assert-EccBackupPath $path
    [void][IO.Directory]::CreateDirectory($path)
    Assert-EccBackupPath $path
    foreach($key in 'TEMP','TMP'){
        $old=[Environment]::GetEnvironmentVariable($key,'Process')
        if($old -and ![string]::Equals($old.TrimEnd('\'),$path,[StringComparison]::OrdinalIgnoreCase)){
            [Environment]::SetEnvironmentVariable(('ECC_ORIGINAL_'+$key),$old,'Process')
        }
        [Environment]::SetEnvironmentVariable($key,$path,'Process')
    }
}

function Assert-EccToolRoot([string]$Base) {
    Assert-EccBackupPath $Base
    if([IO.DriveInfo]::new($Base.Substring(0,3)).DriveType -ne 'Fixed' -or
       (![string]::Equals($PSScriptRoot,"$Base\Tools",[StringComparison]::OrdinalIgnoreCase) -and
        (![string]::Equals([IO.Path]::GetDirectoryName($PSScriptRoot),"$Base\Requirements\Updates",[StringComparison]::OrdinalIgnoreCase) -or
         [IO.Path]::GetFileName($PSScriptRoot) -notmatch '\Aworker-[a-f0-9]{32}\z'))){
        throw 'Run from the local ECC installation.'
    }
    Assert-EccBackupPath $PSScriptRoot
    Assert-EccSnapshotScope $Base
}

function Assert-EccRecoveryOwner([string]$Base) {
    # Check direct markers only. Nested game trees outside the application
    # paths are never traversed. A shared application/server root is ambiguous.
    foreach($relative in '','Desktop','Desktop\Web','Desktop\Host','Desktop\Host\bin',
        'Desktop\Host\bin\Portable','Modules','Tools','Backups','Backups\EccUpdates','Requirements','Requirements\Updates'){
        $folder=if($relative){"$Base\$relative"}else{$Base}
        Assert-EccBackupPath $folder
        if(![IO.Directory]::Exists($folder)){continue}
        foreach($name in [IO.Directory]::EnumerateFileSystemEntries($folder)){
            if([IO.Path]::GetFileName($name) -match '\A(?:HytaleServer\.jar|Assets\.zip|server\.jar|minecraft_server.*\.jar|server\.properties|level\.dat|bedrock_server\.exe|FactoryServer\.exe|PalServer\.exe|ShooterGameServer\.exe|ArkAscendedServer\.exe|RustDedicated\.exe|TerrariaServer\.exe|valheim_server\.exe|7DaysToDieServer\.exe|ProjectZomboidServer.*\.exe|SPT\.Server\.exe|Aki\.Server\.exe)\z'){
                throw 'Application recovery cannot share a directory with a game server.'
            }
        }
    }
}

function Assert-EccSnapshotScope([string]$Base,[hashtable]$Io,[string]$ProfileSource=$Base) {
    # A saved game may be anywhere, even inside an ECC-owned directory.
    # A remote alias cannot be resolved safely without contacting a share.
    Assert-EccRecoveryOwner $ProfileSource
    $profiles="$ProfileSource\Profiles"
    Assert-EccBackupPath $profiles
    try{$attributes=[IO.File]::GetAttributes($profiles)}catch [IO.FileNotFoundException]{return}catch [IO.DirectoryNotFoundException]{return}
    if(!($attributes -band [IO.FileAttributes]::Directory)){throw 'Invalid ECC profiles directory.'}
    try {
        foreach($file in [IO.DirectoryInfo]::new($profiles).EnumerateFiles('*.json')){
            if(($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $file.Length -gt 1MB){throw}
            for($retry=0;;$retry++){
                try {
                    Assert-EccBackupPath $file.FullName
                    $text=[IO.File]::ReadAllText($file.FullName)
                    if($retry){$Io.Category='other';$Io.Operation='validate'}
                    break
                } catch {
                    if(!$Io){throw}
                    $Io.Category='profiles';$Io.Operation='read'
                    if(!(Wait-EccBackupFile $Io $_.Exception $retry)){throw}
                }
            }
            if(!$text.TrimStart().StartsWith('{')){throw}
            $saved=ConvertFrom-Json -InputObject $text -ErrorAction Stop
            $folder=$null
            foreach($key in 'FolderPath','WorkingDirectory','Executable','BackupDir','ConfigRoot','ConfigRoots',
                'ServerLogRoot','ServerLogPath','ServerLogFile','FikaLogPath','SavePath','WorldPath','SaveDirectory','WorldDirectory'){
                if(!$saved.PSObject.Properties[$key]){continue}
                if($key -ne 'ConfigRoots' -and $saved.$key -is [array]){throw}
                foreach($value in @($saved.$key)){
                    if($null -eq $value -or ($value -is [string] -and !$value.Trim())){continue}
                    if($value -isnot [string]){throw}
                    $path=[Environment]::ExpandEnvironmentVariables($value).Replace('/','\')
                    # Windows PowerShell rejects wildcard leaves in GetDirectoryName.
                    if($key -in 'ServerLogFile','ServerLogPath'){$path=$path -replace '[*?](?=[^\\]*\z)','_'}
                    if($key -ne 'FolderPath' -and ![IO.Path]::IsPathRooted($path)){
                        if(!$folder){throw}
                        $path=[IO.Path]::Combine($folder,$path)
                    }
                    if($key -in 'ServerLogPath','ServerLogFile','FikaLogPath','Executable'){$path=[IO.Path]::GetDirectoryName($path)}
                    if($path -notmatch '^[a-z]:\\' -or $path.Substring(3) -match '[:*?"<>|%]|~[0-9]|[. ](\\|$)'){throw}
                    if([IO.DriveInfo]::new($path.Substring(0,3)).DriveType -ne 'Fixed'){throw}
                    $path=[IO.Path]::GetFullPath($path).TrimEnd('\')
                    if($key -eq 'FolderPath'){$folder=$path}
                    if([string]::Equals($Base,$path,[StringComparison]::OrdinalIgnoreCase) -or $Base.StartsWith("$path\",[StringComparison]::OrdinalIgnoreCase)){throw}
                    if($path.Length -gt 2){Assert-EccBackupPath $path}
                    if(!$path.StartsWith("$Base\",[StringComparison]::OrdinalIgnoreCase)){continue}
                    $relative=$path.Substring($Base.Length+1)
                    if($relative -match '\A(?:Config|Profiles|Desktop|Modules|Tools|Logs|Notices|Packaging|Artwork|Layouts|Exports|Backups|Requirements)(?:\\|\z)'){throw}
                }
            }
        }
    } catch {
        if($Io -and $Io.Operation -eq 'read'){throw}
        throw 'Cannot separate ECC and game data. Check saved server and backup folders before updating.'
    }
}

# One bounded set of stage records per offline worker. Never log file names.
function Start-EccUpdateWork {
    $script:EccUpdateWork=[pscustomobject]@{
        trees=[Collections.Generic.List[object]]::new()
        copies=[Collections.Generic.List[object]]::new()
        deletedFiles=0
    }
}

function Get-EccUpdateWork {
    Get-Variable EccUpdateWork -Scope Script -ValueOnly -ErrorAction SilentlyContinue
}

function Get-EccBackupDigest([string]$Path,[ref]$Length) {
    $hash=[Security.Cryptography.SHA256]::Create()
    try {
        $stream=[IO.File]::OpenRead($Path)
        try {
            $digest=[BitConverter]::ToString($hash.ComputeHash($stream)).Replace('-','')
            if ($Length) { $Length.Value=$stream.Position }
            $digest
        }
        finally { $stream.Dispose() }
    } finally { $hash.Dispose() }
}

function Get-EccBackupFileCategory([string]$Relative) {
    switch -Regex ($Relative) {
        '^Config\\' {'configuration';return}
        '^Profiles\\' {'profiles';return}
        '^Logs\\' {'logs';return}
        '^(Desktop|Modules|Tools)\\|^[^\\]+\.(exe|bat|ps1)$' {'application';return}
        default {'other'}
    }
}

function Get-EccBackupFailureReason([Exception]$ErrorObject) {
    $cause=$ErrorObject.GetBaseException()
    if ($ErrorObject.Message -in 'Backup inventory mismatch.','Restore source changed.') { return 'inventory-mismatch' }
    if ($cause -is [UnauthorizedAccessException]) { return 'access-denied' }
    if ($cause -is [IO.IOException] -and ($cause.HResult -band 65535) -in 32,33) { return 'file-in-use' }
    if ($cause -is [OperationCanceledException]) { return 'cancelled' }
    'check-incomplete'
}

# Retry only sharing/lock violations. Bound the wait per file and across the
# operation. The caller must recheck paths and verify content on each attempt.
function Wait-EccBackupFile([hashtable]$Io,[Exception]$ErrorObject,[int]$Retry) {
    if ($Retry -ge 3 -or $Io.Retries -ge 12 -or (Get-EccBackupFailureReason $ErrorObject) -ne 'file-in-use') { return $false }
    $delay=150 -shl $Retry
    $Io.Retries++
    # Count across both rollback verifications and the subsequent copy without
    # changing each operation's retry budget or returning extra pipeline data.
    if (Get-Variable EccBackupRetries -Scope Script -ErrorAction SilentlyContinue) { $script:EccBackupRetries++ }
    Write-Verbose "[DEBUG] Waiting for file access. $($Io.Tag) category=$($Io.Category) operation=$($Io.Operation) reason=file-in-use retry=$($Io.Retries) delayMs=$delay"
    Start-Sleep -Milliseconds $delay
    return $true
}

function Get-EccShippedApplicationPaths {
    # Generated from Desktop/Host/Ecc.UpdateFiles.txt. The offline worker can
    # run without a usable host DLL. Its installed text manifest may select a
    # subset of these shipped names, never introduce an unowned destination.
    # Test-EccUpdateBackup.ps1 checks this list against the build input.
    @'
Desktop/Automation.ps1
Desktop/CommandBridge.ps1
Desktop/CommandCatalog.ps1
Desktop/ConfigBridge.ps1
Desktop/CrashPolicy.ps1
Desktop/Credentials.ps1
Desktop/DesktopImages.ps1
Desktop/DiscordBridge.ps1
Desktop/DiscordRules.ps1
Desktop/DiscordTemplates.ps1
Desktop/GameToolsBridge.ps1
Desktop/Host/bin/Portable/Ecc.Desktop.deps.json
Desktop/Host/bin/Portable/Ecc.Desktop.dll
Desktop/Host/bin/Portable/Ecc.Desktop.runtimeconfig.json
Desktop/Host/bin/Portable/Ecc.ProfileTypes.dll
Desktop/Host/bin/Portable/Microsoft.Web.WebView2.Core.dll
Desktop/Host/bin/Portable/Microsoft.Web.WebView2.WinForms.dll
Desktop/Host/bin/Portable/WebView2Loader.dll
Desktop/LocalGuards.ps1
Desktop/ManagedLauncher.ps1
Desktop/MinecraftInventory.ps1
Desktop/ModHistory.ps1
Desktop/ModProvider.ps1
Desktop/ModStaging.ps1
Desktop/ModTransaction.ps1
Desktop/PerformanceBridge.ps1
Desktop/PerformanceSensors.ps1
Desktop/PlayerPolicy.ps1
Desktop/ProfileBridge.ps1
Desktop/ProfileDiscovery.ps1
Desktop/ProfileIdentity.ps1
Desktop/ProfileVerification.ps1
Desktop/PzChanges.ps1
Desktop/PzImport.ps1
Desktop/PzMarket.ps1
Desktop/PzWorkshop.ps1
Desktop/RoutinePolicy.ps1
Desktop/ScheduleStore.ps1
Desktop/ServerBridge.ps1
Desktop/ServerMessages.ps1
Desktop/SettingsBridge.ps1
Desktop/SptForge.ps1
Desktop/SptMods.ps1
Desktop/Start-Preview.ps1
Desktop/Transcript.ps1
Desktop/Web/agents.css
Desktop/Web/agent-tools.css
Desktop/Web/agent-tools.js
Desktop/Web/agents.js
Desktop/Web/art.js
Desktop/Web/browser-preview.js
Desktop/Web/context-menus.css
Desktop/Web/context-menus.js
Desktop/Web/customize.css
Desktop/Web/customize.js
Desktop/Web/dashboard.css
Desktop/Web/dashboard.js
Desktop/Web/desktop.css
Desktop/Web/desktop.js
Desktop/Web/detect.js
Desktop/Web/diagnostics.js
Desktop/Web/discord.css
Desktop/Web/discord.js
Desktop/Web/embed-editor.css
Desktop/Web/embed-editor.js
Desktop/Web/reply-library.css
Desktop/Web/reply-library.js
Desktop/Web/editors.css
Desktop/Web/editors.js
Desktop/Web/header.css
Desktop/Web/header.js
Desktop/Web/icons.js
Desktop/Web/images.js
Desktop/Web/index.html
Desktop/Web/landscape.svg
Desktop/Web/lan-users.css
Desktop/Web/lan-users.js
Desktop/Web/layout.js
Desktop/Web/lifetime.css
Desktop/Web/lifetime.js
Desktop/Web/mod-plan.js
Desktop/Web/mod-view.css
Desktop/Web/mod-view.js
Desktop/Web/operations.css
Desktop/Web/operations.js
Desktop/Web/history.js
Desktop/Web/maintenance.js
Desktop/Web/planning.js
Desktop/Web/planning.css
Desktop/Web/overview-side.css
Desktop/Web/overview-side.js
Desktop/Web/patch-dialogs.css
Desktop/Web/patch-dialogs.js
Desktop/Web/performance.css
Desktop/Web/performance.js
Desktop/Web/personalize.css
Desktop/Web/remote.css
Desktop/Web/remote.html
Desktop/Web/remote.js
Desktop/Web/settings-preview.js
Desktop/Web/settings-runtime.js
Desktop/Web/settings.css
Desktop/Web/settings.js
Desktop/Web/tools.css
Desktop/Web/tools.js
Desktop/Web/window-layout.js
Desktop/Web/windows.js
Desktop/Web/wizard.css
Desktop/Web/wizard.js
Desktop/WorkerTiming.ps1
Modules/ActivityDebug.psm1
Modules/ApiOutcome.psm1
Modules/BoundedLogReader.cs
Modules/CatalogCache.psm1
Modules/Commands.psm1
Modules/ConfigDocuments.psm1
Modules/ConfigFiles.cs
Modules/ContinuousProfileDiskCapture.cs
Modules/DiagnosticPolicy.psm1
Modules/Diagnostics.cs
Modules/Diagnostics.psm1
Modules/DiscordListener.psm1
Modules/DiskCheckpointCoordinator.cs
Modules/DiskProcessIdentity.cs
Modules/DiskTraceConsumer.cs
Modules/DiskTraceCorrelation.cs
Modules/DiskTraceDecoder.cs
Modules/DiskTraceSession.cs
Modules/DiskTraceSession.psm1
Modules/GameImages.psm1
Modules/HardwareMetrics.psm1
Modules/HardwareSetup.psm1
Modules/HttpResources.psm1
Modules/HytaleDeviceAuth.psm1
Modules/HytaleManagement.psm1
Modules/HytaleTransfers.cs
Modules/ImageResolution.psm1
Modules/LaunchTokens.cs
Modules/ManagedOutputCapture.cs
Modules/NativeOutcome.psm1
Modules/Operations.cs
Modules/Operations.psm1
Modules/PerformanceCounterReader.cs
Modules/PerformanceGraph.cs
Modules/PerformanceHistory.cs
Modules/PerformanceHistory.psm1
Modules/PortableRequirements.ps1
Modules/PriorityDescendants.psm1
Modules/PriorityLaunchJob.cs
Modules/PriorityLaunchJob.psm1
Modules/ProcessPriority.psm1
Modules/ProfileDiskActivity.cs
Modules/ProfileDiskActivity.psm1
Modules/ProfileDiskCapture.cs
Modules/ProfileDiskWorker.psm1
Modules/ProfileManager.psm1
Modules/ProfilePerformance.psm1
Modules/ProfileStore.psm1
Modules/PzCommandWrite.cs
Modules/PzImagePack.cs
Modules/PzLifecycleCountdown.cs
Modules/PzLifecycleRequests.psm1
Modules/PzLifecycleWorker.psm1
Modules/PzModCatalog.psm1
Modules/PzPlayerQuery.cs
Modules/ReadinessEvidence.psm1
Modules/RollingProfileDiskAccounting.cs
Modules/ServerDiscovery.psm1
Modules/ServerManager.psm1
Modules/SettingsStore.psm1
Modules/SpawnerCatalogs.psm1
Modules/TcpCommandOutcome.psm1
Modules/Transcript.psm1
Modules/TranscriptCapture.psm1
Modules/UiTheme.cs
Modules/UiTheme.psm1
'@ -split '\r?\n'
}

function Get-EccApplicationPaths([string]$Base) {
    $inventory="$Base\Desktop\Host\Ecc.UpdateFiles.txt"
    Assert-EccBackupPath $inventory
    $seen=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $shipped=[Collections.Generic.HashSet[string]]::new([string[]]@(Get-EccShippedApplicationPaths),[StringComparer]::Ordinal)
    foreach($entry in [IO.File]::ReadAllLines($inventory)){
        if (!$shipped.Contains($entry) -or !$seen.Add($entry)){
            throw 'Invalid application inventory.'
        }
        $entry.Replace('/','\')
    }
    if (!$seen.Contains('Desktop/Host/bin/Portable/Ecc.Desktop.dll')) { throw 'Missing desktop inventory.' }
}

# Only the managed inventory and its parents belong to application recovery.
# A directory name alone never authorizes copying everything underneath it.
function Get-EccSnapshotPaths([string]$Base) {
    $paths=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach($entry in (@(Get-EccApplicationPaths $Base)+'Desktop\Host\Ecc.UpdateFiles.txt')){
        $file="$Base\$entry"
        Assert-EccBackupPath $file
        if(![IO.File]::Exists($file) -and ($entry -ne 'Modules\PerformanceCounterReader.cs' -or [IO.Directory]::Exists($file))){
            throw 'Missing or invalid application file.'
        }
        $part=$entry
        while($part -and $paths.Add($part)){$part=[IO.Path]::GetDirectoryName($part)}
    }
    return ,$paths
}

function Get-EccSnapshotRows([string[]]$Rows,[string]$Base,[string]$Files) {
    # A historical snapshot may have included user data. Neither those rows
    # nor a modified historical inventory can expand the current restore set.
    $installed=@(Get-EccApplicationPaths $Base)
    $saved=@(Get-EccApplicationPaths $Files)
    if(![string]::Equals(($installed -join '|'),($saved -join '|'),[StringComparison]::Ordinal)){
        throw 'Backup inventory mismatch.'
    }
    $managed=Get-EccSnapshotPaths $Files
    $required=[Collections.Generic.HashSet[string]]::new([string[]]($saved+'Desktop\Host\Ecc.UpdateFiles.txt'),[StringComparer]::OrdinalIgnoreCase)
    foreach($row in $Rows){
        $directory=$row.StartsWith('D ')
        $relative=if($directory){$row.Substring(2)}else{$row.Substring(65)}
        if(!$managed.Contains($relative)){continue}
        if($directory -eq $required.Contains($relative)){throw 'Backup inventory mismatch.'}
        if(!$directory){[void]$required.Remove($relative)}
        $row
    }
    [void]$required.Remove('Modules\PerformanceCounterReader.cs')
    if($required.Count){throw 'Backup inventory mismatch.'}
}

function Get-EccBackupTree([string]$Base,[switch]$Installed,[switch]$CheckOnly,[switch]$Sizes,[string]$StageName='', [int]$StagePercent=0, [int]$Expected=0,[hashtable]$Io,
    [ValidateSet('payload','userData','snapshotData','other')][string]$WorkPhase='other',[switch]$RuntimeOnly) {
    if($RuntimeOnly -and (!$Installed -or !$CheckOnly -or $Sizes)){throw 'Runtime scope is only for installed path checks.'}
    if($Installed){
        Assert-EccSnapshotScope $Base $Io
        if(!$CheckOnly){$managed=Get-EccSnapshotPaths $Base}
    }
    $work=Get-EccUpdateWork
    if ($work) {
        $phase=if($RuntimeOnly){'runtimePaths'}elseif($Sizes){'capacity'}elseif($CheckOnly){'paths'}elseif($Installed){'installed'}
            elseif($StageName -eq 'Verifying backup'){'backup'}
            elseif($StageName -eq 'Testing backup restore'){'rehearsalSource'}
            elseif($StageName -eq 'Checking restored files'){'rehearsal'}
            elseif($StageName -eq 'Checking rollback'){'rollback'}else{$WorkPhase}
        $pass=[pscustomobject]@{phase=$phase;files=0;dirs=0;hashed=0;hashedBytes=0L;elapsedMs=0L;complete=$false}
        $work.trees.Add($pass)
        $watch=[Diagnostics.Stopwatch]::StartNew()
    }
    try {
    $observer=Get-Variable EccProgressCallback -Scope Script -ValueOnly -ErrorAction SilentlyContinue
    $pulse=[Diagnostics.Stopwatch]::StartNew()
    $hashed=0
    $pending=New-Object 'Collections.Generic.Stack[string]'
    $pending.Push($Base)
    while ($pending.Count) {
        foreach ($path in [IO.Directory]::GetFileSystemEntries($pending.Pop())) {
            $relative=$path.Substring($Base.Length+1)
            if ($relative -match '^(?:Backups\\EccUpdates|Requirements\\Updates)$') {
                if ($Installed) { continue }
                throw 'Unexpected updater work in backup.'
            }
            if ($relative -match '^(?:\.git|ECC-Git|ECC-Signing|Desktop\\Host\\[^\\]+\.csproj)$') {
                throw 'Developer installations cannot be updated.'
            }
            # Do not inspect links under unrelated game or personal paths.
            if($Installed -and !$CheckOnly -and !$managed.Contains($relative)){continue}
            if($Installed -and $CheckOnly -and $relative -notmatch '^(?:(?:Desktop|Modules|Tools|Config|Profiles)(?:\\|$)|Requirements(?:$|\\(?:DotNet|Runtime|WebView2)(?:\\|$)))' -and
               !($RuntimeOnly -and $relative -in 'Requirements\Downloads','Requirements\Staging')){continue}
            $attributes=[IO.File]::GetAttributes($path)
            if (($attributes -band [IO.FileAttributes]::ReparsePoint) -or $relative -match '[. ]$') {
                throw 'Unsafe entry in portable installation.'
            }
            if($RuntimeOnly -and $relative -in 'Requirements\Downloads','Requirements\Staging'){
                # The offline prerequisite bootstrap may read archives or open
                # setup.lock here. Check those entries without walking game jobs.
                foreach($entry in [IO.Directory]::GetFiles($path)){Assert-EccBackupPath $entry}
            }
            if($Installed){
                if(!$CheckOnly){
                    if(!$managed.Contains($relative)){continue}
                    Assert-EccBackupPath $path
                }elseif($relative -notmatch '^(?:(?:Desktop|Modules|Tools|Config|Profiles)(?:\\|$)|Requirements(?:$|\\(?:DotNet|Runtime|WebView2)(?:\\|$)))'){continue}
            }
            if ($attributes -band [IO.FileAttributes]::Directory) {
                # Before extraction only the prerequisite and verifier paths
                # are consumed. Admission and the snapshot still walk all data.
                if($RuntimeOnly -and $relative -notmatch '^(?:(?:Requirements|Modules|Desktop\\Host\\bin\\Portable)(?:\\.*)?|Desktop(?:\\Host(?:\\bin)?)?)$'){continue}
                if($work){$pass.dirs++}
                if(!$Installed -or $relative -ne 'Backups'){$pending.Push($path)}
                "D $relative"
                continue
            }
            if($work){$pass.files++}
            if(!$Installed){Assert-EccBackupPath $path}
            if ($Sizes) {
                ([IO.FileInfo]::new($path)).Length
            } elseif (!$CheckOnly) {
                $hashed++
                if($StageName -and $observer -and ($hashed -eq 1 -or $pulse.ElapsedMilliseconds -ge 200)){
                    $pulse.Restart()
                    $position=$StagePercent
                    $detail="File $hashed"
                    if($Expected -gt 0){
                        $detail+=" of $Expected"
                        $position+=[int](7*[Math]::Min(1.0,($hashed-1)/$Expected))
                    }
                    & $observer $StageName $position 'Calculating file checksums.' ([IO.Path]::GetFileName($path)) $detail
                }
                for ($retry=0;;$retry++) {
                    try {
                        if ($retry) { Assert-EccBackupPath $path }
                        if($work){
                            $length=0L
                            $digest=Get-EccBackupDigest $path ([ref]$length)
                            $pass.hashed++
                            $pass.hashedBytes+=$length
                        }else{$digest=Get-EccBackupDigest $path}
                        if ($retry) { $Io.Category='other' }
                        break
                    } catch {
                        if (!$Io) { throw }
                        $Io.Category=Get-EccBackupFileCategory $relative
                        if (!(Wait-EccBackupFile $Io $_.Exception $retry)) { throw }
                    }
                }
                "$digest $relative"
            }
        }
    }
    if($work){$pass.complete=$true}
    }finally{if($work){$pass.elapsedMs=$watch.ElapsedMilliseconds}}
}

function Copy-EccBackupTree([string[]]$Rows,[string]$Source,[string]$Target,[switch]$Restore,[switch]$Rehearse,[Collections.Generic.List[string]]$CreatedFiles,[hashtable]$Io,
    [switch]$ApplyPayload,[switch]$VerifyTreeAfterCopy,[long]$TotalBytes=-1) {
    if($ApplyPayload){$Restore=$true}
    # The caller verifies the transaction. Independently constrain every row
    # and both ends of the copy before creating even the first directory.
    Assert-EccBackupPath $Source
    Assert-EccBackupPath $Target
    $comparison=[StringComparison]::OrdinalIgnoreCase
    if($Rehearse){
        if(!$Restore -or $ApplyPayload -or $Source -notmatch '^(.+)\\Backups\\EccUpdates\\[a-z0-9_-][a-z0-9_.-]*\\Files$' -or
           ![string]::Equals($Target,([IO.Path]::GetDirectoryName($Source)+'\Probe'),$comparison)){throw 'Invalid rehearsal location.'}
        $installation=$Matches[1]
    }else{
        $installation=if($Restore){$Target}else{$Source}
        $other=if($Restore){$Source}else{$Target}
        if($Restore -and $other.StartsWith("$installation\Requirements\Updates\",$comparison)){$ApplyPayload=$true}
        elseif($ApplyPayload -or !$other.StartsWith("$installation\Backups\EccUpdates\",$comparison) -or
            $other.Substring($installation.Length) -notmatch '\A\\Backups\\EccUpdates\\[a-z0-9_-][a-z0-9_.-]*\\Files\z'){
            throw 'Invalid application recovery location.'
        }
    }
    Assert-EccToolRoot $installation
    $selection=@(Get-EccApplicationPaths $installation)
    $inventoryText=$selection -join '|'
    if(!$ApplyPayload){$selection+='Desktop\Host\Ecc.UpdateFiles.txt'}
    $allowed=[Collections.Generic.Dictionary[string,string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach($entry in $selection){
        $allowed[$entry]='file'
        $parentPath=[IO.Path]::GetDirectoryName($entry)
        while($parentPath -and !$allowed.ContainsKey($parentPath)){
            $allowed[$parentPath]='directory'
            $parentPath=[IO.Path]::GetDirectoryName($parentPath)
        }
    }
    $Rows=[string[]]$Rows.Clone()
    foreach($line in $Rows){
        if($line -cnotmatch '\A(D|[A-F0-9]{64}) (.+)\z'){throw 'Invalid application recovery row.'}
        $item=$Matches[2]
        if(!$allowed.ContainsKey($item) -or (($Matches[1] -ceq 'D') -ne ($allowed[$item] -eq 'directory'))){
            throw 'Unlisted or invalid application recovery entry.'
        }
        [void]$allowed.Remove($item)
    }
    $work=Get-EccUpdateWork
    $count=0
    $pulse=[Diagnostics.Stopwatch]::StartNew()
    $report=Get-Variable EccProgressCallback -Scope Script -ValueOnly -ErrorAction SilentlyContinue
    if($Rehearse){$step='Testing backup restore';$start=64;$span=4}
    elseif(!$Restore){$step='Creating backup';$start=25;$span=30}
    elseif(!$ApplyPayload -and $Source -like '*\Backups\EccUpdates\*'){
        $step='Restoring backup';$start=25;$span=70
        # A manual rollback copies selected application rows directly.
        $manual=!$Io
        if ($manual) {
            $parent=Get-Variable offlineTransactionId -ValueOnly -ErrorAction SilentlyContinue
            if($parent -isnot [string] -or $parent -cnotmatch '\A[a-f0-9]{32}\z'){$parent='none'}
            $Io=@{Tag="source=EccUpdateBackup.ps1 request=$([guid]::NewGuid().ToString('N')) parent=$parent action=Restore attempt=1";Retries=0}
        }
    }
    else{$step='Installing update';$start=70;$span=22}
    if($work){
        $phase=if($Rehearse){'rehearsal'}elseif(!$Restore){'backup'}elseif($step -eq 'Installing update'){'apply'}else{'restore'}
        $pass=[pscustomobject]@{phase=$phase;files=0;copied=0;copiedBytes=0L;replaced=0;added=0;unchanged=0;unchangedBytes=0L;verified=0;elapsedMs=0L;complete=$false}
        # One-based input row numbers identify mutations without copying
        # private file names or hashes into the diagnostic history.
        if($Restore -and !$Rehearse){
            $pass | Add-Member -NotePropertyName replacedRows -NotePropertyValue ([Collections.Generic.List[int]]::new())
            $pass | Add-Member -NotePropertyName addedRows -NotePropertyValue ([Collections.Generic.List[int]]::new())
        }
        $work.copies.Add($pass)
        $watch=[Diagnostics.Stopwatch]::StartNew()
        $processed=0L
        if($TotalBytes -lt 0 -and ($phase -ne 'restore' -or !$manual)){
            $origin=@{backup='installed';rehearsal='rehearsalSource';apply='payload';restore='rollback'}[$phase]
            for($i=$work.trees.Count-1;$i -ge 0;$i--){
                $tree=$work.trees[$i]
                if($tree.phase -eq $origin){
                    if($tree.complete -and $tree.files+$tree.dirs -eq $Rows.Count){$TotalBytes=$tree.hashedBytes}
                    break
                }
            }
        }
    }
    try {
    foreach ($row in $Rows) {
        $digest,$relative=$row.Split([char[]]' ',2)
        $count++
        if($report -and ($count -eq 1 -or $count -eq $Rows.Count -or $pulse.ElapsedMilliseconds -ge 160)){
            $pulse.Restart()
            $position=$start+[int]($span*($count-1)/$Rows.Count)
            $name=[IO.Path]::GetFileName($relative)
            $detail="Item $count of $($Rows.Count)"
            if($work -and $TotalBytes -ge 0){
                & $report $step $position 'Checking and copying files.' $name $detail $processed $TotalBytes
            }else{& $report $step $position 'Checking and copying files.' $name $detail}
            # Progress handlers may yield to other work. Recheck ownership
            # after that boundary, without rereading the list for every row.
            Assert-EccSnapshotScope $installation $Io
            if(![string]::Equals($inventoryText,((Get-EccApplicationPaths $installation) -join '|'),[StringComparison]::Ordinal)){
                throw 'Backup inventory mismatch.'
            }
            $pulse.Restart()
        }
        $to=[IO.Path]::Combine($Target,$relative)
        Assert-EccBackupPath $to
        if ($digest -eq 'D') {
            [void][IO.Directory]::CreateDirectory($to)
            continue
        }
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($to))
        $from=[IO.Path]::Combine($Source,$relative)
        Assert-EccBackupPath $from
        if($work){$pass.files++}
        if ($Rehearse) {
            # Never replace an existing entry in the supposedly empty probe.
            [IO.File]::Copy($from,$to,$false)
            $CreatedFiles.Add($to)
        } elseif ($Restore) {
            for ($retry=0;;$retry++) {
                $operation='read'
                try {
                    if ($retry) { Assert-EccBackupPath $to; Assert-EccBackupPath $from }
                    $exists=[IO.File]::Exists($to)
                    $length=0L
                    if ($exists -and (Get-EccBackupDigest $to ([ref]$length)) -ceq $digest) {
                        if($work){$pass.unchanged++;$pass.unchangedBytes+=$length;$pass.verified++}
                        break
                    }
                    # Publish only a verified copy, without writing through a hard link.
                    $operation='copy'
                    $temp=[IO.Path]::Combine([IO.Path]::GetDirectoryName($to),[IO.Path]::GetRandomFileName())
                    [IO.File]::Copy($from,$temp)
                    try {
                        if ((Get-EccBackupDigest $temp ([ref]$length)) -cne $digest) { throw 'Restore source changed.' }
                        if($work){$pass.copied++;$pass.copiedBytes+=$length}
                        $operation='replace'
                        if ($exists) { [IO.File]::Replace($temp,$to,[NullString]::Value) }
                        else { [IO.File]::Move($temp,$to) }
                        if($work){
                            if($exists){$pass.replaced++;$pass.replacedRows.Add($count)}
                            else{$pass.added++;$pass.addedRows.Add($count)}
                        }
                    } finally {
                        if ([IO.File]::Exists($temp)) {
                            # Copy inherits read-only attributes. Only clear them on our temporary copy.
                            Assert-EccBackupPath $temp
                            if ([IO.File]::GetAttributes($temp) -band [IO.FileAttributes]::ReadOnly) {
                                [IO.File]::SetAttributes($temp,[IO.FileAttributes]::Normal)
                            }
                            [IO.File]::Delete($temp)
                        }
                    }
                    $operation='verify'
                    if ((Get-EccBackupDigest $to) -cne $digest) { throw 'Backup copy verification failed.' }
                    if($work){$pass.verified++}
                    break
                } catch {
                    if (!$Io) { throw }
                    $Io.Category=Get-EccBackupFileCategory $relative
                    $Io.Operation=$operation
                    if (Wait-EccBackupFile $Io $_.Exception $retry) { continue }
                    if ($manual) {
                        $reason=Get-EccBackupFailureReason $_.Exception
                        throw "Portable backup Restore failed at line $($_.InvocationInfo.ScriptLineNumber). category=$($Io.Category) operation=$operation retries=$($Io.Retries) reason=$reason"
                    }
                    throw
                }
            }
            if ($retry) { $Io.Category='other'; $Io.Operation='validate' }
            if($work){$processed+=$length}
            continue
        } else {
            # Never stage a different file from the one inspected, even
            # briefly. Keep the source read-locked through the copy.
            $lease=[IO.File]::OpenRead($from)
            try{
                Assert-EccBackupPath $from
                if((Get-EccBackupDigest $from) -cne $digest){throw 'Restore source changed.'}
                [IO.File]::Copy($from,$to)
            }finally{$lease.Dispose()}
        }
        if($work){
            $length=([IO.FileInfo]::new($to)).Length
            $pass.copied++;$pass.copiedBytes+=$length;$processed+=$length
        }
        # The transaction always reopens and hashes the entire snapshot and
        # probe against the original manifest before advancing. Standalone
        # callers still verify each copy here.
        if(!$VerifyTreeAfterCopy){
            if ((Get-EccBackupDigest $to) -cne $digest) { throw 'Backup copy verification failed.' }
            if($work){$pass.verified++}
        }
    }
    if($work -and $report -and $TotalBytes -gt 0 -and $processed -eq $TotalBytes){
        & $report $step ($start+$span) 'File processing finished.' '' $detail $processed $TotalBytes
    }
    if($work){$pass.complete=$true}
    }finally{if($work){$pass.elapsedMs=$watch.ElapsedMilliseconds}}
}

function Invoke-EccBackupOperation([ValidateSet('Create','Verify','Restore')][string]$Action,[string]$Root,[string]$Destination) {
    $ErrorActionPreference='Stop'
    $backupTimer=[Diagnostics.Stopwatch]::StartNew()
    # The enclosing transaction owns the parent. Never use the session token or a path as an ID.
    $parent=Get-Variable offlineTransactionId -ValueOnly -ErrorAction SilentlyContinue
    if($parent -isnot [string] -or $parent -cnotmatch '\A[a-f0-9]{32}\z'){$parent='none'}
    $tag="source=EccUpdateBackup.ps1 request=$([guid]::NewGuid().ToString('N')) parent=$parent action=$Action attempt=1"
    $io=@{Tag=$tag;Category='other';Operation='validate';Retries=0}
    $stage='validate-path'
    $result='failed'
    try {
        Write-Verbose "[DEBUG] Offline backup operation $Action started. $tag stage=$stage"
        $report=Get-Variable EccProgressCallback -Scope Script -ValueOnly -ErrorAction SilentlyContinue
        $dest=[IO.Path]::GetFullPath($Destination).TrimEnd('\')
        Assert-EccBackupPath $dest
        if ($dest -notmatch '^(.+)\\Backups\\EccUpdates\\[a-z0-9_-][a-z0-9_.-]*$') { throw 'Unexpected backup location.' }
        $base=$Matches[1]
        Assert-EccToolRoot $base
        if ($Action -ne 'Verify' -and ![string]::Equals([IO.Path]::GetFullPath($Root).TrimEnd('\'),$base,[StringComparison]::OrdinalIgnoreCase)) { throw 'Backup root mismatch.' }
        $files="$dest\Files"
        $manifest="$dest\Manifest.txt"
        if ($Action -eq 'Create') {
            $stage='create-snapshot'
            if($report){& $report 'Preparing backup' 18 'Building a file inventory and calculating checksums.'}
            if (Test-Path -LiteralPath $dest) { throw 'Backup already exists.' }
            [string[]]$original=@(Get-EccBackupTree $base -Installed -StageName 'Preparing backup' -StagePercent 18)
            if (!($original -match '^[A-F0-9]{64} ')) { throw 'Empty installation.' }
            [Array]::Sort($original,[StringComparer]::Ordinal)
            [void][IO.Directory]::CreateDirectory($files)
            Copy-EccBackupTree $original $base $files -VerifyTreeAfterCopy
            [IO.File]::WriteAllLines($manifest,$original)
        }
        $stage='verify-snapshot'
        $io.Operation='verify'
        Assert-EccBackupPath $files
        Assert-EccBackupPath $manifest
        if($report){
            if($Action -eq 'Create'){& $report 'Verifying backup' 56 'Comparing the backup against the original files.'}
            else{& $report 'Checking rollback' 20 'Verifying the previous installation before restoring files.'}
        }
        if($Action -eq 'Create'){
            [string[]]$rows=@(Get-EccBackupTree $files -StageName 'Verifying backup' -StagePercent 56 -Expected @($original -notmatch '^D ').Count)
        }else{
            [string[]]$rows=@(Get-EccBackupTree $files -StageName 'Checking rollback' -StagePercent 20 -Io $io)
        }
        [Array]::Sort($rows,[StringComparer]::Ordinal)
        $io.Category='manifest'
        if (!($rows -match '^[A-F0-9]{64} ') -or
            ![string]::Equals(($rows -join [char]10),([IO.File]::ReadAllLines($manifest) -join [char]10),[StringComparison]::Ordinal)) {
            throw 'Backup inventory mismatch.'
        }
        $restoreRows=@(Get-EccSnapshotRows $rows $base $files)
        if ($Action -eq 'Restore') {
            $stage='restore-snapshot'
            $io.Category='other'
            $io.Operation='validate'
            # Neither current nor restored profiles may designate ECC files
            # as game content. Check both before changing the installation.
            Assert-EccSnapshotScope $base $io $files
            Get-EccBackupTree $base -Installed -CheckOnly -Io $io | Out-Null
            # Older snapshots can contain complete game installs. Verify the
            # entire original manifest above but never replay excluded data.
            Copy-EccBackupTree $restoreRows $files $base -Restore -Io $io
        }
        $result='verified'
        Write-Verbose "[CONTEXT] $Action completed and the portable backup passed verification. $tag stage=$stage"
    } catch {
        $reason=Get-EccBackupFailureReason $_.Exception
        if($reason -eq 'cancelled'){$result='cancelled'}
        $detail="category=$($io.Category) operation=$($io.Operation) retries=$($io.Retries) reason=$reason"
        $next=if($reason -eq 'inventory-mismatch'){'Backup files differ from Manifest.txt. Keep ECC closed and compare the snapshot with a known good copy before recovery.'}
            elseif($reason -eq 'file-in-use'){'Close the application holding the file and verify the backup before recovery.'}
            else{'Keep ECC closed. Check the backup folder permissions and verify Manifest.txt before recovery.'}
        Write-Verbose "[ERROR] Backup $Action $result. $tag stage=$stage $detail. $next"
        Write-Verbose "[CONTEXT] $tag stage=$stage result=$result. No further retries. Treat any partial copy as unverified."
        throw "Portable backup $Action failed at line $($_.InvocationInfo.ScriptLineNumber). $detail"
    } finally { Write-Verbose "[PERF] Backup $Action elapsed_ms=$($backupTimer.ElapsedMilliseconds) $tag stage=$stage result=$result queueMs=0 retries=$($io.Retries) skipped=0" }
}

function New-EccUpdateBackup {
    [CmdletBinding()]param([Parameter(Mandatory)][string]$Root,[Parameter(Mandatory)][string]$Destination)
    Invoke-EccBackupOperation Create $Root $Destination
}
function Test-EccUpdateBackup {
    [CmdletBinding()]param([Parameter(Mandatory)][string]$Destination)
    Invoke-EccBackupOperation Verify '' $Destination
}
function Restore-EccUpdateBackup {
    [CmdletBinding()]param([Parameter(Mandatory)][string]$Root,[Parameter(Mandatory)][string]$Destination)
    Invoke-EccBackupOperation Restore $Root $Destination
}
