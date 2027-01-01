#requires -Version 5.1
# Run in a fresh Windows PowerShell process. No desktop launches, vendor downloads or real profiles.
[CmdletBinding()]param()
$ErrorActionPreference='Stop'
$repo=Split-Path $PSScriptRoot
if($repo -notmatch '^[a-z]:\\' -or [IO.DriveInfo]::new($repo.Substring(0,3)).DriveType -ne 'Fixed'){throw 'Use local desktop storage'}
$evidence="$repo\Docs\Recovery-02\Transaction"
for($d=$evidence;$d;$d=[IO.Path]::GetDirectoryName($d)){
    if([IO.Directory]::Exists($d) -and [IO.File]::GetAttributes($d) -band [IO.FileAttributes]::ReparsePoint){throw 'Redirected fixture path'}
}
[void][IO.Directory]::CreateDirectory($evidence)
$fixture=(New-Item -ItemType Directory -Path "$evidence\txn-$([guid]::NewGuid().ToString('N').Substring(0,10))").FullName
$app="$fixture\ECC"
$store="$app\Backups\EccUpdates"
$pending="$store\Pending.txt"
$stage="$app\Requirements\Updates\Synthetic"
$candidate="$stage\Files"
$game="$app\Games\Dedicated"
$settings="$app\Config\settings.json"
$inventory='Desktop\Host\Ecc.UpdateFiles.txt'
$managed=[string[]]@('Desktop\Host\bin\Portable\Ecc.Desktop.dll','Desktop\Automation.ps1','Modules\ServerManager.psm1','Modules\PerformanceCounterReader.cs')
$dll=$managed[0];$module=$managed[2];$reader=$managed[3]
$checks=[Collections.Generic.List[string]]::new()
$inputs=[ordered]@{}
$oldTemp=$env:TEMP;$oldTmp=$env:TMP
function Check([string]$case,$ok){if(!$ok){throw "Failed $case"};$checks.Add($case)}
function Refused([string]$case,[scriptblock]$work,[string]$expected){
    try{& $work}catch{if($_.Exception.Message -notlike $expected){throw};$checks.Add($case);return}
    throw "Expected refusal $case"
}
function Hash($path){(Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash}
function Save-Text($path,$text){
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
    [IO.File]::WriteAllText($path,$text)
}
function Assert-State($case){
    foreach($item in $protected.Keys){if((Hash "$app\$item") -cne $protected[$item]){throw "State changed in $case"}}
    Check "$case-protected" (![IO.File]::Exists("$game\server.ini") -and (Hash "$stage\package.zip") -ceq $zipHash)
}
function Assert-Version($case,$version){
    $expected=if($version -eq 1){$original}else{$next}
    foreach($item in $managed){
        $path="$app\$item"
        if($item -eq $reader -and $version -eq 1){if([IO.File]::Exists($path)){throw "Reader remained $case"};continue}
        if((Hash $path) -cne $expected[$item]){throw "Wrong version $case"}
    }
    Check "$case-version" ([Reflection.AssemblyName]::GetAssemblyName("$app\$dll").Version.Major -eq $version)
    Assert-State $case
}
function Assert-Manifest($folder){
    $files=@(Get-ChildItem -LiteralPath "$folder\Files" -Force -File -Recurse)
    if($files.Count -ne $original.Count){throw 'Snapshot file count differs'}
    $rows=[IO.File]::ReadAllLines("$folder\Manifest.txt")
    foreach($file in $files){
        $relative=$file.FullName.Substring("$folder\Files\".Length)
        if(!$original.Contains($relative) -or (Hash $file.FullName) -cne $original[$relative] -or
           "$($original[$relative]) $relative" -cnotin $rows){throw 'Unexpected recovery file or hash'}
    }
    if(@($rows -notmatch '^D ').Count -ne $files.Count -or ($rows -match 'Games|Logs|Profiles|Unrelated|Config\\|Requirements')){throw 'Forbidden manifest entry'}
    if([IO.Directory]::Exists("$folder\Probe")){throw 'Probe remained'}
}
try{
    $env:TEMP=$env:TMP=[IO.Directory]::CreateDirectory("$fixture\Temp").FullName
    [void][IO.Directory]::CreateDirectory("$app\Tools")
    foreach($file in 'Tools/EccUpdateTransaction.ps1','Tools/EccUpdateBackup.ps1','Tools/Test-EccUpdateTransaction.ps1','Docs/Hytale-02/Classic/Fixture.cs'){
        $inputs[$file]=Hash "$repo\$file"
    }
    Copy-Item -LiteralPath "$PSScriptRoot\EccUpdateTransaction.ps1","$PSScriptRoot\EccUpdateBackup.ps1" "$app\Tools"
    . "$app\Tools\EccUpdateTransaction.ps1"
    Add-Type -LiteralPath "$repo\Docs\Hytale-02\Classic\Fixture.cs"
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $original=[ordered]@{};$next=[ordered]@{}
    foreach($version in 1,2){
        $versionRoot=if($version -eq 1){$app}else{$candidate}
        $hashes=if($version -eq 1){$original}else{$next}
        [void][IO.Directory]::CreateDirectory((Split-Path "$versionRoot\$dll"))
        Save-Text "$fixture\Version.cs" ('[assembly:System.Reflection.AssemblyVersion("'+$version+'.0.0.0")] public sealed class SyntheticEcc {}')
        & "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:library "/out:$versionRoot\$dll" "$fixture\Version.cs"
        if($LASTEXITCODE){throw 'Fixture assembly compilation failed'}
        foreach($file in $managed){
            if($file -eq $reader -and $version -eq 1){continue}
            if($file -ne $dll){Save-Text "$versionRoot\$file" "# Synthetic $file v$version"}
            $hashes[$file]=Hash "$versionRoot\$file"
        }
    }
    Save-Text "$app\$inventory" (($managed -replace '\\','/') -join "`r`n")
    $original[$inventory]=Hash "$app\$inventory"
    [IO.Compression.ZipFile]::CreateFromDirectory($candidate,"$stage\package.zip")
    $zipHash=Hash "$stage\package.zip"
    $zip=[IO.Compression.ZipFile]::OpenRead("$stage\package.zip")
    try{
        $entries=@($zip.Entries | ForEach-Object {$_.FullName.Replace('/','\')})
        Check 'exact-package-members' ($entries.Count -eq $managed.Count -and !(Compare-Object $managed $entries -CaseSensitive))
    }finally{$zip.Dispose()}
    $protected=[ordered]@{}
    foreach($file in 'Games\Dedicated\world.sav','Games\Dedicated\backups\old.zip','Logs\unchanged.log','Config\access.bin',
        'Modules\Unrelated.psm1','Customer.txt','Config\settings.json'){
        Save-Text "$app\$file" '{"synthetic":"before"}'
        $protected[$file]=Hash "$app\$file"
    }
    foreach($id in 1..8){
        $file="Profiles\$id.json"
        Save-Text "$app\$file" (@{Prefix="P$id";FolderPath=$game;BackupDir='backups'}|ConvertTo-Json -Compress)
        $protected[$file]=Hash "$app\$file"
    }
    $payload=@(foreach($path in $managed){"$($next[$path]) $path"})
    $apply={Copy-EccBackupTree $payload $candidate $app -ApplyPayload}
    $options=@{Root=$app;ApplyVerified=$apply;RequiredBytes=4096L;VerifiedTargets=$managed;PreviousVersion='1.0.0';VerifiedReaderDigest=$next[$reader]}
    # Finish setup writes explicitly before measuring the read-only control.
    # Pin directory timestamps to known values so a subsequent write is observable.
    $dirs='Games\Dedicated\backups','Games\Dedicated','Games','Profiles','Logs'
    $stamp=[datetime]::new(2020,1,1,0,0,0,[DateTimeKind]::Utc)
    foreach($relative in $dirs){[IO.Directory]::SetLastWriteTimeUtc("$app\$relative",$stamp)}
    # A directory's first timestamp lookup after fixture creation can deliver
    # Changed on the parent watcher. Measure that read alone before ECC starts.
    $control=[HyWatch]::new($app)
    try{
        # Probe all freshly populated protected directories before starting
        # the transaction. Keep the transaction watcher strict for every path.
        $beforeTimes=@{}
        foreach($relative in 'Games','Games\Dedicated','Games\Dedicated\backups','Profiles','Logs'){
            $beforeTimes[$relative]=[IO.Directory]::GetLastWriteTimeUtc("$app\$relative").Ticks
        }
        Start-Sleep -Milliseconds 1000
        $allowed=@($beforeTimes.Keys|ForEach-Object {"Changed|$_"})
        Check 'metadata-control' (!$control.Overflow -and !($control.Events.ToArray() | Where-Object {$_ -notin $allowed}))
        foreach($relative in $beforeTimes.Keys){
            Check "metadata-$relative" ($beforeTimes[$relative] -eq [IO.Directory]::GetLastWriteTimeUtc("$app\$relative").Ticks)
        }
    }finally{$control.Dispose()}
    $watcher=[HyWatch]::new($app)
    try{
        & {
            function Get-EccBackupTree([string]$Base,[switch]$Installed,[switch]$Sizes){
                if(!$Installed -or !$Sizes){throw 'Unexpected work before size check'}
                [long][IO.DriveInfo]::new($Base.Substring(0,3)).TotalSize
            }
            Refused 'low-space-apply' {Invoke-EccOfflineTransaction @options -ConfirmHealth {$true}} 'Insufficient space for backup*'
        }
        $locked=[IO.File]::Open("$app\$module",'Open','Read','None')
        try{
            Refused 'locked-before-apply' {Invoke-EccOfflineTransaction @options -ConfirmHealth {$true}} '*used by another process*'
        }finally{$locked.Dispose()}
        Check 'no-early-snapshot' (![IO.File]::Exists($pending) -and ![IO.Directory]::GetDirectories($store).Count)
        Assert-Version 'preflight' 1
        foreach($item in @(
            @{Name='denied';Health={$false}},
            @{Name='startup-failure';Health={throw 'fixture startup failure'}},
            @{Name='ambiguous';Health={'unknown';$true}}
        )){
            Refused $item.Name {Invoke-EccOfflineTransaction @options -ConfirmHealth $item.Health} 'Update rejected. Previous files restored.'
            Assert-Version $item.Name 1
        }
        # Exercise the real copy loop. The final row notification follows earlier replacements.
        $script:EccProgressCallback={param($stageName,$pct,$message,$leaf)
            if($stageName -eq 'Installing update' -and $leaf -eq 'PerformanceCounterReader.cs'){throw 'Synthetic interruption'}
        }
        try{
            Refused 'interrupted-apply' {Invoke-EccOfflineTransaction @options -ConfirmHealth {$true} -BeforeRestore {throw 'Hold recovery'}} 'Hold recovery'
        }finally{Remove-Variable EccProgressCallback -Scope Script}
        $record=[IO.File]::ReadAllText($pending)
        $interrupted="$store\$($record.Substring(0,32))"
        Assert-Manifest $interrupted
        Check 'partial-install' ((Hash "$app\$dll") -eq $next[$dll] -and ![IO.File]::Exists("$app\$reader"))
        $manifestPath="$interrupted\Manifest.txt"
        $valid=[IO.File]::ReadAllBytes($manifestPath)
        [IO.File]::AppendAllText($manifestPath,'D Games')
        try{
            Refused 'manifest-tamper' {Invoke-EccOfflineTransaction -Root $app -Recover} 'Backup inventory changed.'
            Check 'tamper-no-restore' ((Hash "$app\$dll") -eq $next[$dll] -and [IO.File]::ReadAllText($pending) -ceq $record)
        }finally{[IO.File]::WriteAllBytes($manifestPath,$valid)}
        Refused 'overlap' {Invoke-EccOfflineTransaction @options -ConfirmHealth {$true}} 'Recover the previous*'
        $realCapacity=(Get-Command Assert-EccRecoverySpace).ScriptBlock
        $denyCapacity={
            function Assert-EccRecoverySpace($Base,$Snapshot,$Digest,$Drive){& $realCapacity $Base $Snapshot $Digest @{AvailableFreeSpace=0L}}
            Invoke-EccOfflineTransaction @action
        }
        $action=@{Root=$app;Recover=$true}
        Refused 'low-space-recovery' $denyCapacity 'Insufficient space for application recovery.'
        Check 'pending-preserved' ([IO.File]::ReadAllText($pending) -ceq $record -and (Hash "$app\$dll") -eq $next[$dll])
        Invoke-EccOfflineTransaction -Root $app -Recover
        Invoke-EccOfflineTransaction -Root $app -Recover
        Assert-Version 'recovered' 1
        Refused 'health-changed-settings' {Invoke-EccOfflineTransaction @options -ConfirmHealth {
            Save-Text $settings '{"synthetic":"changed-by-fixture"}';$true
        }} 'Update rejected. Previous files restored.'
        Check 'preserve-concurrent-setting' ([IO.File]::ReadAllText($settings) -ceq '{"synthetic":"changed-by-fixture"}')
        $protected['Config\settings.json']=Hash $settings
        Assert-Version 'settings-refusal' 1
        Invoke-EccOfflineTransaction @options -ConfirmHealth {$true}
        Assert-Version 'committed' 2
        $commit=Get-ChildItem "$store\*\Committed.txt"
        $folder=$commit.DirectoryName
        Assert-Manifest $folder
        $claim=[IO.File]::ReadAllText($commit.FullName)
        Refused 'stale-selection' {Invoke-EccOfflineTransaction -Root $app -Rollback -ExpectedVersion '0.9.0'} 'Rollback selection changed.'
        $action=@{Root=$app;Rollback=$true;ExpectedVersion='1.0.0'}
        Refused 'low-space-rollback' $denyCapacity 'Insufficient space for application recovery.'
        Check 'committed-still-available' (![IO.File]::Exists($pending) -and [IO.File]::Exists($commit.FullName))
        Save-Text $settings '{"synthetic":"post-install-edit"}'
        $protected['Config\settings.json']=Hash $settings
        $script:EccProgressCallback={param($stageName,$pct,$message,$leaf)
            if($stageName -eq 'Restoring backup' -and $leaf -eq 'ServerManager.psm1'){throw 'Synthetic interruption'}
        }
        try{Refused 'interrupted-rollback' {Invoke-EccOfflineTransaction @action} 'Synthetic interruption'}
        finally{Remove-Variable EccProgressCallback -Scope Script}
        Check 'mixed-restart-state' ((Hash "$app\$dll") -eq $original[$dll] -and (Hash "$app\$module") -eq $next[$module] -and
            [IO.File]::ReadAllText($pending) -ceq "rollback $claim")
        Save-Text "$folder\Manual.txt" 'wrong'
        Refused 'inconsistent-claim' {Invoke-EccOfflineTransaction -Root $app -Recover} 'Recovery scope is unclear.'
        Check 'invalid-marker-no-write' ((Hash "$app\$module") -eq $next[$module])
        Save-Text "$folder\Manual.txt" $claim
        Invoke-EccOfflineTransaction -Root $app -Recover
        Assert-Version 'manual-recovered' 1
        Check 'reader-proof' (![IO.File]::Exists("$app\$reader") -and @(Get-ChildItem "$folder\Added-*.cs").Count -eq 1)
        Invoke-EccOfflineTransaction @options -ConfirmHealth {$true}
        Save-Text $pending "rollback $claim"
        Refused 'consumed-pointer' {Invoke-EccOfflineTransaction -Root $app -Recover} 'Recovery scope is unclear.'
        Assert-Version 'replay-refused' 2
        [IO.File]::Delete($pending)
        Invoke-EccOfflineTransaction @action
        Assert-Version 'final-rollback' 1
        $manifestHashes=@(foreach($snapshot in [IO.Directory]::GetDirectories($store)){
            Assert-Manifest $snapshot
            Hash "$snapshot\Manifest.txt"
        })
        Check 'complete-manifests' ($manifestHashes.Count -ge 7 -and ![IO.File]::Exists($pending))
        Start-Sleep -Milliseconds 300
    }finally{$watcher.Dispose()}
    $events=$watcher.Events.ToArray()
    Check 'watcher' (!$watcher.Overflow -and $events.Count -gt 0)
    foreach($relative in $beforeTimes.Keys){
        Check "unchanged-$relative" ($beforeTimes[$relative] -eq [IO.Directory]::GetLastWriteTimeUtc("$app\$relative").Ticks)
    }
    $unexpected=@($events -match '\|(Games|Profiles|Logs)(\\|$)|\|(Modules\\Unrelated\.psm1|Customer\.txt|Config\\access\.bin)$')
    if($unexpected.Count){throw "Failed zero-protected-events $($unexpected -join ', ')"}
    Check 'zero-protected-events' ($unexpected.Count -eq 0)
    Check 'zero-transient-protected-payloads' (!($events -match '\\(Files|Probe)\\(Games|Profiles|Config|Logs|Requirements|Customer\.txt|Modules\\Unrelated\.psm1)(\\|$)'))
    foreach($file in $inputs.Keys){if((Hash "$repo\$file") -ne $inputs[$file]){throw "Refresh changed input $file"}}
}finally{
    $env:TEMP=$oldTemp;$env:TMP=$oldTmp
    if((Split-Path $fixture -Parent) -ceq $evidence -and (Split-Path $fixture -Leaf) -match '^txn-[a-f0-9]{10}$'){
        Remove-Item -LiteralPath $fixture -Force -Recurse
    }
}
$report=[ordered]@{Utc=[datetime]::UtcNow.ToString('o');Inputs=$inputs;Shell="$($PSVersionTable.PSEdition) $($PSVersionTable.PSVersion)";Pid=$PID
    Scope='Offline transaction, versioned synthetic assemblies and exact test ZIP. No signature, launcher, real ECC, game or Owner acceptance. Faults via copy progress and callback. Capacity simulated. FileSystemWatcher is local path evidence, without kernel attribution.'
    Original=$original;Candidate=$next;Package=$zipHash;ManifestHashes=$manifestHashes;Assertions=$checks
    Watcher=[ordered]@{Events=$events.Count;Overflow=$false;ProtectedEvents=0;ReadOnlySetupControl=$control.Events.ToArray()
        SyntheticSettingChange='Config/settings.json deliberately edited by fixture during health test and after commit'}
    Removed=!(Test-Path -LiteralPath $fixture)}
$json=$report|ConvertTo-Json -Depth 8
$sha=[Security.Cryptography.SHA256]::Create()
try{$digest=[BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($json))).Replace('-','')}finally{$sha.Dispose()}
[IO.File]::WriteAllText("$evidence\receipt-$($digest.Substring(0,10)).json",$json)
"PASS $($checks.Count) checks. $($manifestHashes.Count) recovery manifests. Receipt $digest"
