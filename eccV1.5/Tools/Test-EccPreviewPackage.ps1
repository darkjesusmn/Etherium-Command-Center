# Verify both local release candidates by default. Never extract or run archive contents.
[CmdletBinding()]
param(
    [switch]$ListFiles,
    [ValidateSet("Preview","Phase3")][string]$PackageFolder="Preview",
    [ValidateSet('Both','Portable','Offline')][string]$Variant='Both',
    [ValidatePattern('^[a-f0-9]{32}$')][string]$CandidateId
)
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
if ($root.StartsWith('\\')) {throw 'Local desktop verification required.'}
$manifest=Get-Content -LiteralPath (Join-Path $root 'Packaging\RuntimeFiles.json') -Raw|ConvertFrom-Json
if($manifest.SchemaVersion -ne 1){throw 'Unsupported runtime manifest'}
$entries=$manifest.Files
. "$PSScriptRoot\PreviewCatalogAssets.ps1"
$commands=([IO.File]::ReadAllText("$root\Packaging\FirstRun\CommandCatalog.json")|ConvertFrom-Json).Games
$requiredCommands=@{'7 Days to Die'=87;Hytale=78;Palworld=24;'Project Zomboid'=50;Minecraft=27;Satisfactory=7;Valheim=8}
foreach($game in $requiredCommands.Keys){
    if($commands.$game.Commands.Count -lt $requiredCommands[$game]){throw "Incomplete command catalog for $game."}
}
$vanilla=@{MinecraftVanillaItemCatalog=1283;HytaleVanillaItemCatalog=405;ProjectZomboidVanillaItemCatalog=4894;ProjectZomboidVanillaVehicleCatalog=241}
foreach($name in $vanilla.Keys){
    if(([IO.File]::ReadAllText("$root\Config\$name.json")|ConvertFrom-Json).Count -lt $vanilla[$name]){throw "Incomplete $name."}
}
$files=@($entries | Where-Object {
    $_.Source -like 'Desktop\*' -or $_.Source -in 'Modules\PortableRequirements.ps1','Requirements\Windows-x64.json',
        'Config\Branding\ECC.ico','Config\Branding\official-ecc-logo.png','Config\Branding\patchy.png'
} | ForEach-Object { $_.Source })
$dependencies=@('Config\DefaultProfileTemplates.json','Config\LaunchArgCatalog.json','Modules\ConfigDocuments.psm1','Modules\HardwareMetrics.psm1')
$dependencies+='Modules\PerformanceCounterReader.cs'
$dependencies+=@('Modules\SpawnerCatalogs.psm1','Modules\GameImages.psm1','Modules\ImageResolution.psm1','Modules\PzImagePack.cs')
$dependencies+=@('Modules\DiscordListener.psm1','Modules\Commands.psm1','Modules\PzModCatalog.psm1','Packaging\FirstRun\CommandCatalog.json',
    'Config\ProjectZomboidVanillaItemCatalog.json','Config\ProjectZomboidVanillaVehicleCatalog.json',
    'Config\MinecraftVanillaItemCatalog.json','Config\HytaleVanillaItemCatalog.json')
foreach($module in 'ServerManager.psm1','ProcessPriority.psm1','PriorityDescendants.psm1','PriorityLaunchJob.psm1','ManagedOutputCapture.cs',
    'HytaleDeviceAuth.psm1','PzLifecycleRequests.psm1','HttpResources.psm1','ApiOutcome.psm1','NativeOutcome.psm1',
    'ReadinessEvidence.psm1','TcpCommandOutcome.psm1','ServerDiscovery.psm1','HytaleManagement.psm1',
    'ActivityDebug.psm1','PriorityLaunchJob.cs','HytaleTransfers.cs','PzLifecycleWorker.psm1','PzLifecycleCountdown.cs',
    'PzCommandWrite.cs','BoundedLogReader.cs','PzPlayerQuery.cs'){
    $dependencies+='Modules\'+$module
}
foreach($module in 'Transcript.psm1','TranscriptCapture.psm1','ProfileStore.psm1','SettingsStore.psm1','ProfileManager.psm1','CatalogCache.psm1','Diagnostics.psm1','Diagnostics.cs','Operations.psm1','Operations.cs','UiTheme.psm1','UiTheme.cs','DiagnosticPolicy.psm1','LaunchTokens.cs','ConfigFiles.cs'){
    $dependencies+='Modules\'+$module
}
$dependencies+=@('Tools\EccUpdateWorker.ps1','Tools\EccUpdateWindow.ps1','Tools\Recover-EccUpdate.ps1','Desktop\Host\Ecc.UpdateFiles.txt','Tools\EccUpdateBackup.ps1','Tools\EccUpdateTransaction.ps1','Tools\OperatorTrace.ps1','Tools\CreateEccShortcut.ps1','Check CPU Sensors.bat','Tools\CheckCpuSensors.ps1','Check Profile Drive Capture.bat',
    'Tools\ReadDiagnostics.ps1','Tools\DiagnosticGapContext.psm1','Tools\DiagnosticUiSpanContext.psm1')
$dependencies+=@('Modules\HardwareSensors\PawnIO_setup.exe','Recover ECC.cmd')
foreach($module in 'HardwareSetup','ProfilePerformance','PerformanceHistory','ProfileDiskWorker','DiskTraceSession','ProfileDiskActivity'){
    $dependencies+="Modules\$module.psm1"
}
foreach($module in 'PerformanceHistory','PerformanceGraph','DiskTraceSession','DiskTraceConsumer','DiskTraceDecoder','DiskTraceCorrelation','DiskProcessIdentity','ProfileDiskActivity','ProfileDiskCapture','RollingProfileDiskAccounting','ContinuousProfileDiskCapture','DiskCheckpointCoordinator'){
    $dependencies+="Modules\$module.cs"
}
foreach($dependency in $dependencies){
    if(($entries.Source + $manifest.PreviewUtilities) -cnotcontains $dependency){throw "Missing preview dependency: $dependency"}
    $files+=$dependency
}
$files+=@($entries.Source | Where-Object {$_ -like 'Modules\HardwareSensors\*' -and $_ -notlike '*.exe'})
$files+=@(Get-PreviewCatalogAssets -Root $root)
# The host ships the SDK loader and managed wrappers in both variants.
# Verify their notices against the locally installed SDK before packaging.
$sdk=(Get-Content -LiteralPath "$root\Requirements\Windows-x64.json" -Raw|ConvertFrom-Json).Groups[1].Folder
if($sdk -notmatch '^WebView2/SDK/[0-9.]+$'){throw 'Unexpected WebView2 SDK path.'}
foreach($name in 'LICENSE.txt','NOTICE.txt'){
    $notice="Notices\WebView2\$name"
    if((Get-FileHash -LiteralPath "$root\$notice").Hash -ne (Get-FileHash -LiteralPath "$root\Requirements\$sdk\$name").Hash){
        throw "Refresh $notice from the pinned WebView2 SDK."
    }
    $files+=$notice
}

$expected=@{}
foreach($file in $files){
    if($file -match '[:/]|(^|\\)(\.{0,2}|Profiles|Logs|Data|State|Backups|Cache|UserData)(\\|$)' -or
       ($file -like 'Desktop\*' -and $file -notmatch '^Desktop\\(Web\\[\w.-]+\.(js|css|html|svg)|[\w.-]+\.ps1|Start Minecraft Preview\.cmd|Start ECC Preview\.exe|StartingEcc\.cs|Host\\Ecc\.UpdateFiles\.txt|Host\\bin\\Portable\\[\w.-]+\.(dll|json))$')){
        throw "Unexpected preview source: $file"
    }
    $dest=if($file -eq 'Desktop\Start ECC Preview.exe'){'Start ECC Preview.exe'}else{$file.Replace('\','/')}
    $expected.Add($dest,$file)
}
# A full installation must contain every target the updater will replace.
foreach($target in Get-Content -LiteralPath "$root\Desktop\Host\Ecc.UpdateFiles.txt"){
    if(!$expected.ContainsKey($target)){throw "Offline package is missing an update target: $target"}
}
foreach($asset in 'Start ECC Preview.exe','Desktop/Start-Preview.ps1','Desktop/StartingEcc.cs','Desktop/Web/index.html','Desktop/ProfileDiscovery.ps1',
    'Modules/PortableRequirements.ps1','Requirements/Windows-x64.json','Modules/HardwareSensors/LibreHardwareMonitorLib.dll',
    'Config/Branding/ECC.ico','Config/Branding/official-ecc-logo.png','Config/Branding/patchy.png'){
    if(!$expected.ContainsKey($asset)){throw "Missing startup asset: $asset"}
}
foreach($binary in 'Ecc.Desktop.dll','Ecc.ProfileTypes.dll','Ecc.Desktop.deps.json','Ecc.Desktop.runtimeconfig.json',
    'Microsoft.Web.WebView2.Core.dll','Microsoft.Web.WebView2.WinForms.dll','WebView2Loader.dll'){
    if(!$expected.ContainsKey("Desktop/Host/bin/Portable/$binary")){throw "Missing host dependency: $binary"}
}
$html=Get-Content -Raw -LiteralPath (Join-Path $root 'Desktop\Web\index.html')
foreach($match in [regex]::Matches($html,'(?:src|href)="(?:\./)?([\w.-]+\.(?:css|js))')){
    if(!$expected.ContainsKey('Desktop/Web/'+$match.Groups[1].Value)){throw "Missing web asset: $match"}
}
if($ListFiles){return $files}

Add-Type -AssemblyName System.IO.Compression.FileSystem,System.IO.Compression
$hashes=@{}
foreach($key in $expected.Keys){
    $hashes[$key]=(Get-FileHash -LiteralPath (Join-Path $root $expected[$key]) -Algorithm SHA512).Hash
}
$spec=Get-Content -LiteralPath (Join-Path $root 'Requirements\Windows-x64.json') -Raw|ConvertFrom-Json
$variants=if($Variant -eq 'Both'){'Portable','Offline'}else{$Variant}
$failed=$false
foreach($kind in $variants){
    $name='eccV1.5-Portable-Preview'
    $required=[Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
    foreach($key in $hashes.Keys){$required.Add($key,$hashes[$key])}
    if($kind -eq 'Offline'){
        $name+='-Offline'
        foreach($pkg in $spec.Groups.Packages){
            $leaf=[IO.Path]::GetFileName(([uri]$pkg.Url).AbsolutePath)
            if(!$leaf -or $pkg.Sha512 -notmatch '^[0-9a-f]{128}$'){throw 'Invalid download pin'}
            $required.Add("Requirements/Downloads/$leaf",$pkg.Sha512)
        }
        if($required.Count -eq $hashes.Count){throw 'No download pins'}
    }
    $path=Join-Path $root "Packaging\$PackageFolder\$name.zip"
    if($CandidateId){$path+='.'+$CandidateId}
    $issues=[Collections.Generic.List[string]]::new()
    try {
        $zip=[IO.Compression.ZipFile]::OpenRead($path)
        try {
            foreach($entry in $zip.Entries){
                $key=$entry.FullName
                if(!$required.ContainsKey($key)){
                    $issues.Add("Unexpected or duplicate $key")
                    continue
                }
                $stream=$entry.Open()
                try {$actual=(Get-FileHash -InputStream $stream -Algorithm SHA512).Hash}
                finally {$stream.Dispose()}
                if(!$entry.Length -or $actual -ne $required[$key]){$issues.Add("Content mismatch $key")}
                [void]$required.Remove($key)
            }
            foreach($missing in $required.Keys){$issues.Add("Missing $missing")}
        } finally {$zip.Dispose()}
    } catch {$issues.Add($_.Exception.Message)}
    if($issues.Count){$failed=$true}
    [pscustomobject]@{Variant=$kind;Passed=($issues.Count -eq 0);IssueCount=$issues.Count;Issues=($issues -join ', ')}
}
if($failed){throw 'Preview package verification failed.'}
