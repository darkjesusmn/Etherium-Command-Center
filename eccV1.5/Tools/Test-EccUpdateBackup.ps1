#requires -Version 5.1
[CmdletBinding()]param()
$ErrorActionPreference='Stop'
$project=Split-Path -Parent $PSScriptRoot
if($project.StartsWith('\\') -or [IO.DriveInfo]::new($project.Substring(0,3)).DriveType -ne 'Fixed'){throw 'Use a local desktop checkout.'}
$evidence="$project\Docs\Recovery-02\Backup"
$id=[guid]::NewGuid().ToString('N')
$scratch="$evidence\$id"
$app="$scratch\ECC"
$store="$app\Backups\EccUpdates"
$dest="$store\trial"
$inventory='Desktop\Host\Ecc.UpdateFiles.txt'
$dll='Desktop\Host\bin\Portable\Ecc.Desktop.dll'
$reader='Modules\PerformanceCounterReader.cs'
$module='Modules\ServerManager.psm1'
$profileFile="$app\Profiles\SF.json"
$game="$app\Nested game"
$link="$app\Linked game"
$external="$scratch\External"
$source=[ordered]@{}
foreach($path in 'Tools\EccUpdateBackup.ps1','Tools\Test-EccUpdateBackup.ps1',$inventory){
    $source[$path]=(Get-FileHash -LiteralPath "$project\$path").Hash
}
$checks=[Collections.Generic.List[string]]::new()
function Confirm-Case([string]$Label,[bool]$Condition){
    if(!$Condition){throw "Failed $Label"}
    $checks.Add($Label)
}
function Assert-BackupRefused([string]$Label,[scriptblock]$Action) {
    try { & $Action } catch {
        if ($_.Exception.Message -like 'Portable backup * failed*') {$checks.Add($Label);return}
        throw
    }
    throw "Expected refusal for $Label"
}
function Write-Fixture([string]$Path,[string]$Content){
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($Path))
    [IO.File]::WriteAllText($Path,$Content)
}
function Write-LegacyManifest {
    [string[]]$legacy=@(Get-EccBackupTree "$dest\Files")
    [Array]::Sort($legacy,[StringComparer]::Ordinal)
    [IO.File]::WriteAllLines("$dest\Manifest.txt",$legacy)
}
function Get-Payload([string]$Folder){
    $map=[ordered]@{}
    foreach($file in Get-ChildItem -LiteralPath "$Folder\Files" -Recurse -File -Force | Sort-Object FullName){
        $relative=$file.FullName.Substring($Folder.Length+7)
        $map[$relative]=(Get-FileHash -LiteralPath $file.FullName).Hash
    }
    return $map
}
function Read-UserFingerprints {
    foreach($file in $personal.Keys | Sort-Object) { (Get-FileHash -LiteralPath $file).Hash }
}
$subscriptions=@()
[void][IO.Directory]::CreateDirectory($evidence)
[void](New-Item -ItemType Directory -Path $scratch)
try{
    [void][IO.Directory]::CreateDirectory("$app\Tools")
    [IO.File]::Copy("$PSScriptRoot\EccUpdateBackup.ps1","$app\Tools\EccUpdateBackup.ps1")
    . "$app\Tools\EccUpdateBackup.ps1"
    $shipped=[IO.File]::ReadAllLines("$project\$inventory")
    Confirm-Case 'Shipped paths match the build inventory in order and case' ([string]::Equals(($shipped -join '|'),((Get-EccShippedApplicationPaths) -join '|'),[StringComparison]::Ordinal))
    $appFiles=@($dll,$module,'Desktop\Web\mod-view.js','Desktop\GameToolsBridge.ps1')
    $installed=@($appFiles+$reader | ForEach-Object {$_.Replace('\','/')})
    foreach($entry in $appFiles){Write-Fixture "$app\$entry" "old-$entry"}
    Write-Fixture "$app\$inventory" ($installed -join [Environment]::NewLine)
    $original=[ordered]@{}
    foreach($entry in ($appFiles+$inventory)){$original[$entry]=(Get-FileHash -LiteralPath "$app\$entry").Hash}
    $personal=[ordered]@{
        "$app\Config\Settings.json"='{"fixture":1}';"$app\Config\Credentials.bin"='dummy'
        "$app\Config\Schedules.json"='{}';"$app\Logs\History.txt"='log';"$app\Access\Users.json"='{}'
        "$app\Artwork\icon.png"='image';"$app\Layouts\personal.json"='{}';"$app\Start.bat"='inert'
        "$app\Modules\Personal.psm1"='unrelated';"$app\Modules\ProfileManager.psm1"='unlisted shipped name'
        "$app\Desktop\Web\unrelated.js"='unrelated';"$app\Unclassified\file.txt"='unrelated'
        "$app\Requirements\Updates\job"='pending';"$app\Requirements\GameWork\game.dat"='inert'
        "$app\Backups\EccUpdates\prior\old"='old';"$app\Backups\Game\archive.zip"='inert'
        "$game\world\level.dat"='synthetic world';"$game\mods\example.jar"='synthetic mod'
        "$game\server.properties"='synthetic game settings';"$game\Modules\ServerManager.psm1"='game file'
        "$external\world\save.bin"='external game'
    }
    $personal["$app\Profiles\Other.json"]=@{FolderPath=$external}|ConvertTo-Json -Compress
    foreach($file in $personal.Keys){Write-Fixture $file $personal[$file]}
    $profileText=@{FolderPath=$game;ConfigRoots=@('config',"$game\extra");BackupDir='backup'}|ConvertTo-Json -Compress
    Write-Fixture $profileFile $profileText
    $before=@(Read-UserFingerprints)
    [void](New-Item -ItemType Junction -Path $link -Target $external)
    # Pin directory times before subscribing. A delayed setup notification
    # must match both the pinned time and the final contents.
    $gameTimes=@{}
    foreach($directory in @($game,$external)+@(Get-ChildItem -LiteralPath $game,$external -Directory -Recurse -Force|ForEach-Object FullName)){
        [IO.Directory]::SetLastWriteTimeUtc($directory,[datetime]::UtcNow.AddMinutes(-2))
        $gameTimes[$directory]=[IO.Directory]::GetLastWriteTimeUtc($directory).Ticks
    }
    $watch=[IO.FileSystemWatcher]::new($scratch)
    $watch.IncludeSubdirectories=$true
    $watch.InternalBufferSize=65536
    foreach($kind in 'Created','Deleted','Changed','Renamed','Error'){
        $name="$id-$kind";$subscriptions+=$name
        Register-ObjectEvent -InputObject $watch -EventName $kind -SourceIdentifier $name
    }
    $watch.EnableRaisingEvents=$true
    $probe="$app\probe.tmp"
    [IO.File]::WriteAllText($probe,'')
    [IO.File]::Delete($probe)
    Assert-BackupRefused 'Outside portable boundary' {New-EccUpdateBackup $app "$scratch\Backups\EccUpdates\outside"}
    $lease=[IO.File]::Open("$app\$dll",'Open','ReadWrite','None')
    try{Assert-BackupRefused 'Locked managed file' {New-EccUpdateBackup $app "$store\locked"}}finally{$lease.Dispose()}
    $lease=[IO.File]::Open("$game\world\level.dat",'Open','Read','None')
    try{
        $sizes=@(Get-EccBackupTree $app -Installed -Sizes | Where-Object {$_ -is [long]})
        Confirm-Case 'Capacity counts only selected files' ($sizes.Count -eq $original.Count)
        New-EccUpdateBackup $app $dest
    }finally{$lease.Dispose()}
    Test-EccUpdateBackup $dest
    Assert-BackupRefused 'Existing snapshot never overwritten' {New-EccUpdateBackup $app $dest}
    $actual=Get-Payload $dest
    $manifest=[IO.File]::ReadAllLines("$dest\Manifest.txt")
    $manifestHash=(Get-FileHash -LiteralPath "$dest\Manifest.txt").Hash
    Confirm-Case 'Manifest and physical payload contain exactly selected files' ($actual.Count -eq $original.Count -and @($manifest -notmatch '^D ').Count -eq $original.Count)
    foreach($entry in $original.Keys){
        Confirm-Case "Manifest bytes $entry" ($actual[$entry] -ceq $original[$entry] -and $manifest -ccontains "$($original[$entry]) $entry")
    }
    foreach($entry in $appFiles){[IO.File]::WriteAllText("$app\$entry",'new')}
    [IO.File]::WriteAllText("$app\Config\Settings.json",'{"fixture":2}')
    $personal["$app\Config\Settings.json"]='{"fixture":2}'
    [IO.File]::WriteAllText("$app\Logs\History.txt",'new log')
    $personal["$app\Logs\History.txt"]='new log'
    $changed=@(Read-UserFingerprints)
    [IO.File]::WriteAllText("$dest\Files\$dll",'bad')
    Assert-BackupRefused 'Tampered backup verification' {Test-EccUpdateBackup $dest}
    Assert-BackupRefused 'Tampered restore' {Restore-EccUpdateBackup $app $dest}
    Confirm-Case 'No restore before verification' ([IO.File]::ReadAllText("$app\$module") -ceq 'new')
    [IO.File]::WriteAllText("$dest\Files\$dll","old-$dll")
    $lease=[IO.File]::Open("$app\$dll",'Open','ReadWrite','None')
    try{Assert-BackupRefused 'Locked target' {Restore-EccUpdateBackup $app $dest}}finally{$lease.Dispose()}
    Restore-EccUpdateBackup $app $dest
    Restore-EccUpdateBackup $app $dest
    foreach($entry in $original.Keys){Confirm-Case "Repeat restore $entry" ((Get-FileHash -LiteralPath "$app\$entry").Hash -ceq $original[$entry])}
    $script:EccProgressCallback={param($step) if($step -eq 'Creating backup'){throw [OperationCanceledException]::new('fixture')}}
    try{Assert-BackupRefused 'Cancelled creation' {New-EccUpdateBackup $app "$store\cancelled"}}finally{$script:EccProgressCallback=$null}
    Confirm-Case 'Cancelled result never published' (![IO.File]::Exists("$store\cancelled\Manifest.txt"))
    Start-Sleep -Milliseconds 300
    $watch.EnableRaisingEvents=$false
    $paths=foreach($name in $subscriptions){
        foreach($eventItem in Get-Event -SourceIdentifier $name -ErrorAction SilentlyContinue){
            Remove-Event -EventIdentifier $eventItem.EventIdentifier
            $eventArgs=$eventItem.SourceEventArgs
            if($eventArgs -isnot [IO.FileSystemEventArgs]){throw 'Watcher overflow'}
            foreach($path in @($eventArgs.FullPath,$eventArgs.OldFullPath)){
                if(!$path){continue}
                $relative=$path.Substring($scratch.Length+1)
                if($gameTimes.ContainsKey($path) -and $eventArgs.ChangeType -eq 'Changed' -and
                    [IO.Directory]::GetLastWriteTimeUtc($path).Ticks -eq $gameTimes[$path]){
                    "Unchanged directory time $relative"
                    continue
                }
                if($path -eq $game -or $path.StartsWith("$game\") -or $path -eq $external -or $path.StartsWith("$external\") -or $path.StartsWith("$link\")){throw "Game activity detected $($eventArgs.ChangeType) $relative"}
                if($relative -match '^ECC\\Backups\\EccUpdates\\trial\\Files\\(.+)$' -and !($manifest -ccontains "D $($Matches[1])") -and !$original.Contains($Matches[1])){throw 'Unexpected transient payload entry'}
                "$($eventArgs.ChangeType) $relative"
            }
        }
    }
    Confirm-Case 'Watcher observed ephemeral file' ($paths -contains 'Created ECC\probe.tmp' -and $paths -contains 'Deleted ECC\probe.tmp')
    Confirm-Case 'Publication observed' ($paths -contains 'Created ECC\Backups\EccUpdates\trial\Manifest.txt')
    foreach($directory in $gameTimes.Keys){
        if([IO.Directory]::GetLastWriteTimeUtc($directory).Ticks -ne $gameTimes[$directory]){throw 'Game directory time changed'}
    }
    $fake="$store\direct\Files"
    $unowned='Modules\ProfileManager.psm1'
    $unownedHash=(Get-FileHash -LiteralPath "$app\$unowned").Hash
    foreach($row in "D $dll","$unownedHash $unowned","$unownedHash $game\world\level.dat","$unownedHash Modules","D ..\outside"){
        $refused=$false
        try{Copy-EccBackupTree @("D Desktop",$row) $app $fake}
        catch{if($_.Exception.Message -ne 'Unlisted or invalid application recovery entry.'){throw};$refused=$true}
        Confirm-Case 'Invalid copy row refused before first mutation' ($refused -and ![IO.Directory]::Exists($fake))
    }
    $script:EccProgressCallback={param($step) if($step -eq 'Creating backup'){Write-Fixture $profileFile (@{FolderPath="$app\Modules"}|ConvertTo-Json -Compress)}}
    try{Assert-BackupRefused 'Profile changed during progress callback' {New-EccUpdateBackup $app "$store\race"}}
    finally{$script:EccProgressCallback=$null;Write-Fixture $profileFile $profileText}
    Confirm-Case 'Changed ownership stops before payload writes' (!(Get-ChildItem -LiteralPath "$store\race\Files" -Force))
    $script:EccProgressCallback={param($step) if($step -eq 'Creating backup'){Write-Fixture "$app\$dll" 'replaced'}}
    try{Assert-BackupRefused 'Application bytes changed during progress callback' {New-EccUpdateBackup $app "$store\changed"}}
    finally{$script:EccProgressCallback=$null;Write-Fixture "$app\$dll" "old-$dll"}
    Confirm-Case 'Changed source never entered snapshot' (![IO.File]::Exists("$store\changed\Files\$dll"))
    $invalid=@(@{FolderPath=$app},@{FolderPath=$scratch},@{FolderPath="$app\Desktop\Web"},@{FolderPath=$game;ConfigRoot="$app\Config"},
        @{FolderPath=$game;WorldDirectory="$app\Modules"},@{FolderPath="$app\Backups\EccUpdates"},@{FolderPath=$link},
        @{FolderPath=$game;ConfigRoots=@('config',"$app\Tools\game")},@{FolderPath=$game;ConfigRoot='..\Config'},
        @{FolderPath=$game;ConfigRoots=@('config',@{invalid='invalid'})},@{FolderPath="$app\Requirements\Updates"},@{FolderPath='relative'})
    $i=0
    foreach($bad in $invalid){
        $i++
        Write-Fixture $profileFile ($bad|ConvertTo-Json -Compress)
        Assert-BackupRefused "Profile overlap or ambiguity $i create" {New-EccUpdateBackup $app "$store\unsafe"}
        Assert-BackupRefused "Profile overlap or ambiguity $i restore" {Restore-EccUpdateBackup $app $dest}
    }
    Write-Fixture $profileFile '{broken'
    Assert-BackupRefused 'Unreadable profile' {New-EccUpdateBackup $app "$store\unsafe"}
    Write-Fixture $profileFile $profileText
    Write-Fixture "$app\Modules\HytaleServer.jar" 'inert'
    Assert-BackupRefused 'Unregistered game shares module directory' {New-EccUpdateBackup $app "$store\unsafe"}
    Assert-BackupRefused 'Unregistered game blocks restore' {Restore-EccUpdateBackup $app $dest}
    [IO.File]::Delete("$app\Modules\HytaleServer.jar")
    $catalog=[IO.File]::ReadAllText("$app\$inventory")
    Write-Fixture "$app\$inventory" ($catalog+[Environment]::NewLine+'Modules/Personal.psm1')
    Assert-BackupRefused 'Installed inventory cannot add private modules' {New-EccUpdateBackup $app "$store\unsafe"}
    Write-Fixture "$app\$inventory" $catalog
    Write-Fixture "$dest\Files\$inventory" ($catalog+[Environment]::NewLine+'Modules/ProfileManager.psm1')
    Write-Fixture "$dest\Files\Modules\ProfileManager.psm1" 'unowned promotion'
    Write-LegacyManifest
    Assert-BackupRefused 'Self-consistent snapshot cannot promote unlisted application name' {Test-EccUpdateBackup $dest}
    Assert-BackupRefused 'Self-consistent snapshot cannot expand restore' {Restore-EccUpdateBackup $app $dest}
    Write-Fixture "$dest\Files\$inventory" $catalog
    Write-Fixture "$dest\Files\Games\A\world\legacy.dat" 'synthetic'
    Write-Fixture "$dest\Files\Config\Settings.json" '{}'
    Write-Fixture "$dest\Files\Profiles\SF.json" (@{FolderPath="$app\Config"}|ConvertTo-Json -Compress)
    Write-LegacyManifest
    Assert-BackupRefused 'Legacy profile overlap blocks restore' {Restore-EccUpdateBackup $app $dest}
    Write-Fixture "$dest\Files\Profiles\SF.json" $profileText
    Write-LegacyManifest
    Write-Fixture "$app\$module" 'newer'
    Restore-EccUpdateBackup $app $dest
    Confirm-Case 'Legacy restore filters extra rows' (![IO.Directory]::Exists("$app\Games") -and (Get-FileHash "$app\$module").Hash -ceq $original[$module])
    Confirm-Case 'All mutable data survives in place' ((@(Read-UserFingerprints) -join '|') -ceq ($changed -join '|') -and [IO.File]::ReadAllText($profileFile) -ceq $profileText)
    Confirm-Case 'Settings and log changes retained' (($before -join '|') -cne ($changed -join '|') -and [IO.File]::ReadAllText("$app\Config\Settings.json") -ceq $personal["$app\Config\Settings.json"] -and [IO.File]::ReadAllText("$app\Logs\History.txt") -ceq 'new log')
    [void](New-Item -ItemType HardLink -Path "$app\$reader" -Target "$game\world\level.dat")
    try{Assert-BackupRefused 'Hard-linked managed file' {New-EccUpdateBackup $app "$store\unsafe"}}finally{[IO.File]::Delete("$app\$reader")}
    [void](New-Item -ItemType HardLink -Path "$app\Profiles\alias.json" -Target $profileFile)
    try{Assert-BackupRefused 'Hard-linked profile' {New-EccUpdateBackup $app "$store\unsafe"}}finally{[IO.File]::Delete("$app\Profiles\alias.json")}
    [void][IO.Directory]::CreateDirectory("$app\ECC-Signing")
    Assert-BackupRefused 'Developer tree' {New-EccUpdateBackup $app "$store\unsafe"}
    Confirm-Case 'Unsafe source refused before destination creation' (![IO.Directory]::Exists("$store\unsafe"))
    foreach($key in $source.Keys){if((Get-FileHash -LiteralPath "$project\$key").Hash -cne $source[$key]){throw 'Inputs changed during test'}}
    $receipt=[ordered]@{
        step='02.5';utc=[datetime]::UtcNow.ToString('o');engine=$PSVersionTable.PSVersion.ToString();pid=$PID;source=$source;cases=$checks.Count;passed=$checks
        shippedCount=$shipped.Count;manifestSha256=$manifestHash;manifest=$manifest;payload=$actual
        scope='Synthetic standalone portable snapshot. Selected shipped subset, optional reader absent. Legacy extras injected only after clean snapshot checks. User data retained in place. No server, release or real profile data.'
        watcher='Disposable tree during clean creation, tamper, locked target, restore, repeat and cancellation. Includes harness writes. No kernel attribution.'
        gameFileEvents=0;gameDirectoryTimesMatched=$true;activity=@($paths|Sort-Object -Unique);liveServerTouched=$false
    }
}finally{
    if($watch){$watch.Dispose()}
    foreach($name in $subscriptions){Unregister-Event -SourceIdentifier $name -ErrorAction SilentlyContinue}
    $resolved=(Resolve-Path -LiteralPath $scratch).Path
    if($resolved -cne "$evidence\$id" -or $id -notmatch '^[a-f0-9]{32}$'){throw 'Unexpected test root'}
    if([IO.Directory]::Exists($link) -and ([IO.File]::GetAttributes($link) -band [IO.FileAttributes]::ReparsePoint)){[IO.Directory]::Delete($link)}
    Remove-Item -LiteralPath $resolved -Recurse -Force
}
$receipt | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath "$evidence\receipt-$($PSVersionTable.PSVersion.Major).json" -Encoding utf8
"Passed $($checks.Count) checks on $($PSVersionTable.PSVersion)."
