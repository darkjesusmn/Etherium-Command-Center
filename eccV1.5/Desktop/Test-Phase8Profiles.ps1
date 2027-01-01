# Exercise the real desktop worker with inert local trees and its JSON protocol.
# This never starts a game, requests connection tests or loads saved personal profiles.
$ErrorActionPreference='Stop'
$base=[IO.Path]::GetFullPath((Join-Path (Split-Path $PSScriptRoot) 'Desktop\Host\obj'))
$root=Join-Path $base ('phase8-profiles-'+[guid]::NewGuid().ToString('N'))
$profiles=Join-Path $root 'Profiles'
$games=[ordered]@{
    mc='server.jar';pz='StartServer64.bat';vh='valheim_server.exe';hy='HytaleServer.jar'
    pw='PalServer.exe';sf='FactoryServer.exe';dz='7DaysToDieServer.exe';spt='SPT_Runtime\SPT.Server.exe'
}
function Assert-ProfileTest($ok,$reason){if(!$ok){throw $reason}}
function Invoke-ProfileWorker($action,$body=@{},$expectedError=''){
    $start=[Diagnostics.ProcessStartInfo]::new()
    $start.FileName=Join-Path ([Environment]::SystemDirectory) 'WindowsPowerShell\v1.0\powershell.exe'
    $start.Arguments='-NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "'+$PSScriptRoot+'\ProfileBridge.ps1" -Action '+$action+' -Root "'+$root+'"'
    $start.WorkingDirectory=$root
    $start.UseShellExecute=$false
    $start.CreateNoWindow=$true
    $start.RedirectStandardInput=$start.RedirectStandardOutput=$start.RedirectStandardError=$true
    $start.StandardOutputEncoding=[Text.Encoding]::UTF8
    $start.EnvironmentVariables.Remove('PSModulePath')
    foreach($key in 'USERPROFILE','LOCALAPPDATA','APPDATA','ProgramFiles','ProgramFiles(x86)','JAVA_HOME','PATH'){
        $start.EnvironmentVariables[$key]=$root
    }
    $worker=[Diagnostics.Process]::Start($start)
    try{
        $output=$worker.StandardOutput.ReadToEndAsync()
        $errors=$worker.StandardError.ReadToEndAsync()
        $bytes=[Text.Encoding]::UTF8.GetBytes(($body|ConvertTo-Json -Depth 16 -Compress))
        $worker.StandardInput.BaseStream.Write($bytes,0,$bytes.Length)
        $worker.StandardInput.Close()
        if(!$worker.WaitForExit(65000)){throw "$action timed out"}
        Assert-ProfileTest ($worker.ExitCode -eq 0 -and !$errors.Result) "$action worker failed"
        Assert-ProfileTest ($output.Result -notmatch 'fixture-private') "$action disclosed private data"
        $reply=$output.Result|ConvertFrom-Json
        Assert-ProfileTest ($reply.workerMs -gt 0 -and $reply.setupMs -gt 0 -and $reply.work) "$action missing worker timings"
        if($expectedError){
            Assert-ProfileTest ($reply.ok -eq $false -and $reply.error -match $expectedError) "$action expected $expectedError. Received $($reply.error)"
        }else{
            Assert-ProfileTest ($reply.ok -eq $true) "$action failed for $($body.id). $($reply.error)"
        }
        return $reply
    }finally{
        if(!$worker.HasExited){$worker.Kill();$worker.WaitForExit()}
        $worker.Dispose()
    }
}
function Get-ProfileRequest($row){
    @{prefix=$row.prefix;id=$row.id;revision=$row.revision}
}
function Get-ProfileLibrary($count){
    $library=Invoke-ProfileWorker Refresh
    Assert-ProfileTest (!$library.issues.Count -and $library.profiles.Count -eq $count) "Expected $count readable profiles"
    $library.profiles
}
function Write-InertFile($path){
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
    [IO.File]::WriteAllText($path,'inert fixture')
}
try{
    [void][IO.Directory]::CreateDirectory($root)
    Write-InertFile (Join-Path $root 'java.exe')
    $defaults=(Invoke-ProfileWorker List).defaults
    Assert-ProfileTest ($defaults.Where({$_.id -eq 'spt' -and $_.prefix -eq 'SPT' -and $_.executable -eq 'SPT_Runtime\SPT.Server.exe'}).Count -eq 1) 'SPT default missing or misidentified'
    Assert-ProfileTest ($defaults.Where({$_.id -eq 'ark' -and $_.prefix -eq 'ARK' -and $_.executable -eq 'ShooterGameServer.exe'}).Count -eq 1) 'Ark default missing or misidentified'
    $drafts=@{}
    $current=@{}
    foreach($id in $games.Keys){
        $default=$defaults.Where({$_.id -ceq $id})
        Assert-ProfileTest ($default.Count -eq 1) "$id missing default"
        $folder=Join-Path $root "Game $id"
        Write-InertFile (Join-Path $folder $games[$id])
        if($id -eq 'hy'){Write-InertFile (Join-Path $folder 'Assets.zip')}
        $draft=@{
            id=$id;prefix=$default[0].prefix;profile="Fixture $id";directory=$folder;config=''
            executable=$games[$id];overrideExecutable=$true;args='';overrideArgs=$false
            priority='Below normal';launch='Original';protocol='Disabled';address='';remote='';ram=''
            auto=$false;boot=$false;backup=$false;drain=$false;monitor=$false;readback=$false;waiting=$false
            capacity=12;port=25565;save=10;restart=100;warning=3;poll=10;cpu=80;memory=80;retries=3
        }
        if($id -eq 'hy'){$draft.backup=$true} # Retired legacy preference must stay inert.
        $drafts[$id]=$draft
        $row=(Invoke-ProfileWorker Create $draft).profile
        Assert-ProfileTest ($row.id -ceq $id -and $row.prefix -ceq $draft.prefix -and $row.directory -eq $folder -and $row.executable -ceq $games[$id] -and $row.revision) "$id folder import"
        $current[$id]=$row
    }
    $hyFile=Join-Path $profiles 'Fixture_hy.json'
    $hy=[IO.File]::ReadAllText($hyFile)|ConvertFrom-Json
    Assert-ProfileTest ($hy.StopMethod -eq 'stdin' -and $hy.StdinStopCommand -eq 'stop' -and !$hy.StdinSaveCommand -and
        $hy.SaveMethod -eq 'none' -and !$hy.Commands.save -and !$hy.ExtraCommands.save -and !$hy.BackupDir -and
        !$hy.EccDesktop.backup) 'Hytale default console shutdown without backup'
    $hy.StopMethod='processKill'
    $hy.SaveMethod='stdin'
    $hy.StdinSaveCommand='backup'
    $hy.StdinPreferWindow=$true
    $hy.SaveWaitSeconds=10
    [IO.File]::WriteAllText($hyFile,($hy|ConvertTo-Json -Depth 32))
    $before=(Get-FileHash -LiteralPath $hyFile).Hash
    $current.hy=@(Get-ProfileLibrary 8).Where({$_.id -eq 'hy'})[0]
    Assert-ProfileTest ($current.hy.StopMethod -eq 'stdin' -and !$current.hy.StdinPreferWindow -and $current.hy.SaveWaitSeconds -eq 10 -and
        !$current.hy.StdinSaveCommand -and $current.hy.SaveMethod -eq 'none' -and $current.hy.StdinStopCommand -eq 'stop' -and
        (Get-FileHash -LiteralPath $hyFile).Hash -eq $before) 'Legacy Hytale shutdown projection did not retire backup safely'
    $blocked=Get-ProfileRequest $current.hy
    $blocked.changes=@{StdinSaveCommand='backup'}
    $null=Invoke-ProfileWorker Update $blocked 'native stop command'
    $blocked.changes=@{backup=$true}
    $null=Invoke-ProfileWorker Update $blocked 'no longer creates game backups'
    $blocked=Get-ProfileRequest $current.mc
    $blocked.changes=@{StdinSaveCommand=' /BACKUP world'}
    $null=Invoke-ProfileWorker Update $blocked 'native save or stop command'
    'PASS Hytale native stop without ECC backup, retired switches and unchanged legacy source'
    $clientDir=Join-Path $root 'Valheim'
    Write-InertFile (Join-Path $clientDir 'valheim.exe')
    $client=$drafts.vh.Clone()
    $client.prefix='BAD'
    $client.profile='Client'
    $client.directory=$clientDir
    $null=Invoke-ProfileWorker Create $client 'player client folder.*valheim_server.exe'
    $client.directory=$drafts.vh.directory
    $client.executable='valheim.exe'
    $null=Invoke-ProfileWorker Create $client 'player client.*valheim_server.exe'
    $patch=Get-ProfileRequest $current.vh
    $patch.changes=@{directory=$clientDir}
    $null=Invoke-ProfileWorker Update $patch 'player client folder'
    $patch.changes=@{executable='wrong.bat'}
    [IO.File]::WriteAllText((Join-Path $client.directory 'wrong.bat'),'@start "" "%~dp0valheim.exe" -fixture-private')
    $null=Invoke-ProfileWorker Update $patch 'player client.*valheim_server.exe'
    $patch.changes=@{executable='VALHEIM.EXE'}
    $null=Invoke-ProfileWorker Update $patch 'player client.*valheim_server.exe'
    'PASS Steam client folder, launch file and BAT refused on creation or edit'
    # Simulate importing a legacy JSON profile with privately held settings.
    $legacyFile=Join-Path $profiles 'Imported.json'
    $legacy=[IO.File]::ReadAllText((Join-Path $profiles 'Fixture_mc.json'))|ConvertFrom-Json
    $legacy.GameName='External MC'
    $legacy.Prefix='EXT'
    $legacy.LaunchArgs='--token fixture-private-arg'
    $legacy.EccDesktop.argsVisible=$true
    $legacy|Add-Member -NotePropertyName RconPassword -NotePropertyValue 'fixture-private-credential' -Force
    $legacy|Add-Member -NotePropertyName ThirdPartyData -NotePropertyValue 'fixture-private-extra'
    [IO.File]::WriteAllText($legacyFile,($legacy|ConvertTo-Json -Depth 32))
    $external=@(Get-ProfileLibrary 9).Where({$_.prefix -ceq 'EXT'})[0]
    Assert-ProfileTest ($external.id -ceq 'mc' -and !$external.args) 'Private import'
    $patch=Get-ProfileRequest $external
    $patch.changes=@{capacity=19}
    $external=(Invoke-ProfileWorker Update $patch).profile
    $edited=[IO.File]::ReadAllText($legacyFile)|ConvertFrom-Json
    Assert-ProfileTest ($edited.RconPassword -ceq $legacy.RconPassword -and $edited.LaunchArgs -ceq $legacy.LaunchArgs -and $edited.ThirdPartyData -ceq $legacy.ThirdPartyData -and $edited.ProcessPriority -ceq 'BelowNormal') 'Imported fields lost'
    $null=Invoke-ProfileWorker Remove (Get-ProfileRequest $external)
    Write-Output 'PASS SPT and Ark defaults, imported JSON, private and unknown fields'
    $initial=@(Get-ProfileLibrary 8)
    foreach($row in $initial){
        $id=$row.id
        Assert-ProfileTest ($row.revision -ceq $current[$id].revision) "$id reload changed revision"
        $request=Get-ProfileRequest $row
        $request.changes=@{profile="Edited $id";priority='Above normal';args="--fixture $id";capacity=18;idleEmpty=5}
        $updated=(Invoke-ProfileWorker Update $request).profile
        Assert-ProfileTest ($updated.revision -and $updated.revision -cne $row.revision) "$id update revision"
        $current[$id]=$updated
    }
    foreach($row in (Get-ProfileLibrary 8)){
        $id=$row.id
        $file=Join-Path $profiles "Fixture_$id.json"
        $disk=[IO.File]::ReadAllText($file)|ConvertFrom-Json
        Assert-ProfileTest ($row.revision -ceq $current[$id].revision -and $row.profile -ceq "Edited $id" -and $row.priority -ceq 'Above normal' -and $row.args -ceq "--fixture $id" -and $row.capacity -eq 18 -and $row.idleEmpty -eq 5) "$id edited values lost"
        Assert-ProfileTest ($disk.ProcessPriority -ceq 'AboveNormal' -and $disk.LaunchArgs -ceq $row.args -and $disk.ShutdownIfEmptyAfterLastPlayerLeavesMinutes -eq 5) "$id backend values priority=$($disk.ProcessPriority) argsMatch=$($disk.LaunchArgs -ceq $row.args) idle=$($disk.ShutdownIfEmptyAfterLastPlayerLeavesMinutes)"
        $request=Get-ProfileRequest $row
        $request.mode='offline'
        $verified=Invoke-ProfileWorker Verify $request
        Assert-ProfileTest ($verified.detail.findings.message -contains 'Connection untested.' -and $verified.work.'Invoke-DesktopVerification'.calls -eq 1) "$id offline verification"
        Assert-ProfileTest ((Get-FileHash -LiteralPath $file).Hash -eq $row.revision) "$id verification altered profile"
        Write-Output "PASS $id import, edit, reload, offline verification ($($verified.detail.severity))"
    }
    $draft=$drafts.mc.Clone()
    $draft.profile='Second MC'
    $null=Invoke-ProfileWorker Create $draft 'uses this prefix'
    $draft.prefix='MC2'
    $draft.profile='Edited mc'
    $null=Invoke-ProfileWorker Create $draft 'uses that name'
    $draft.profile='Second MC'
    $copy=(Invoke-ProfileWorker Create $draft).profile
    Assert-ProfileTest ($copy.prefix -ceq 'MC2' -and $copy.directory -eq $current.mc.directory) 'Second profile from same server folder'
    $null=Invoke-ProfileWorker Remove (Get-ProfileRequest $copy)
    $null=Invoke-ProfileWorker Create $draft 'reserves this prefix'
    $stale=Get-ProfileRequest ($initial.Where({$_.id -eq 'mc'})[0])
    $stale.changes=@{capacity=35}
    $null=Invoke-ProfileWorker Update $stale 'changed or disappeared'
    $null=Invoke-ProfileWorker Remove $stale 'changed or disappeared'
    $file=Join-Path $profiles 'Fixture_mc.json'
    $retry=Get-ProfileRequest $current.mc
    $retry.changes=$stale.changes
    # Allow validation and backup, deny replacement of the original file.
    $hold=[IO.File]::Open($file,'Open','Read','Read')
    try{$failed=Invoke-ProfileWorker Update $retry 'Could not verify profile save'}finally{$hold.Dispose()}
    Assert-ProfileTest ($failed.work.CommitProfile.errors -eq 1 -and (Get-FileHash -LiteralPath $file).Hash -eq $current.mc.revision) 'Failed commit changed profile or missing error timing'
    Assert-ProfileTest (!(Get-ChildItem -LiteralPath $profiles -Force | Where-Object Name -Match '^\.ecc-profile-stage-|\.tmp$')) 'Staging files left after failure'
    $reloaded=@(Get-ProfileLibrary 8).Where({$_.id -eq 'mc'})[0]
    Assert-ProfileTest ($reloaded.revision -ceq $retry.revision -and $reloaded.capacity -eq 18) 'Failed write changed library'
    $current.mc=(Invoke-ProfileWorker Update $retry).profile
    Assert-ProfileTest ($current.mc.capacity -eq 35 -and $current.mc.revision -cne $retry.revision) 'Retry failed'
    Write-Output 'PASS duplicate, conflict checks, failed replace, reload and retry'
    foreach($row in (Get-ProfileLibrary 8)){
        Assert-ProfileTest ($row.revision -ceq $current[$row.id].revision) 'Unexpected change before removal'
        $removed=Invoke-ProfileWorker Remove (Get-ProfileRequest $row)
        Assert-ProfileTest ($removed.removed -and [IO.File]::ReadAllText((Join-Path $row.directory $row.executable)) -ceq 'inert fixture') "Removal affected game $($row.id)"
    }
    $null=Get-ProfileLibrary 0
    $recoveries=Invoke-ProfileWorker Recoveries
    $removedCopies=$recoveries.copies.Where({$_.kind -eq 'removed' -and !$_.blocked})
    Assert-ProfileTest ($removedCopies.Count -eq 10 -and !$recoveries.skipped) 'Missing removed copies'
    foreach($copy in $removedCopies){
        if($copy.prefix -in 'MC2','EXT'){continue}
        $restored=(Invoke-ProfileWorker Restore $copy).profile
        Assert-ProfileTest ($restored.revision -ceq $current[$copy.id].revision) "Restore changed $($copy.id)"
    }
    $null=Get-ProfileLibrary 8
    Write-Output 'PASS eight removals and byte-identical restores'
}finally{
    if([IO.Directory]::Exists($root)){
        $resolved=(Resolve-Path -LiteralPath $root).ProviderPath
        if((Split-Path $resolved) -ne $base -or (Split-Path $resolved -Leaf) -notmatch '^phase8-profiles-[a-f0-9]{32}$'){throw 'Unexpected fixture path'}
        Remove-Item -LiteralPath $resolved -Recurse -Force
    }
}
