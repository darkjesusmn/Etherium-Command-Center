# Run with PowerShell 7. Each request gets a fresh Windows PowerShell process.
param([string]$Root=(Split-Path $PSScriptRoot),[switch]$ConfigOnly,[switch]$RemapOnly)
$ErrorActionPreference='Stop'
if($Root.StartsWith('\\')){throw 'Desktop only.'}
$fixture=[IO.Directory]::CreateDirectory((Join-Path $Root ('Desktop\Host\obj\bridge-'+[guid]::NewGuid().ToString('N'))))
function Invoke-ProfileFixture($action,$body=$null,[switch]$Config){
    $scriptName=if($Config){'ConfigBridge.ps1'}else{'ProfileBridge.ps1'}
    $info=[Diagnostics.ProcessStartInfo]::new("$env:windir\System32\WindowsPowerShell\v1.0\powershell.exe")
    $info.UseShellExecute=$false
    $info.CreateNoWindow=$true
    $info.RedirectStandardInput=$true
    $info.RedirectStandardOutput=$true
    $info.StandardOutputEncoding=[Text.Encoding]::UTF8
    $info.StandardInputEncoding=[Text.UTF8Encoding]::new($false)
    [void]$info.Environment.Remove('PSModulePath')
    foreach($arg in '-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File',"$Root\Desktop\$scriptName",'-Action',$action,'-Root',$fixture.FullName){
        $info.ArgumentList.Add($arg)
    }
    $p=[Diagnostics.Process]::Start($info)
    try {
        if($body){$p.StandardInput.Write(($body|ConvertTo-Json -Depth 10 -Compress))}
        $p.StandardInput.Close()
        $text=$p.StandardOutput.ReadToEnd()
        $p.WaitForExit()
        if(!$text){throw 'Missing bridge response.'}
        if($text.Contains('fixture-secret-')){throw 'Profile response exposed private fixture data.'}
        $text|ConvertFrom-Json -AsHashtable
    }finally{$p.Dispose()}
}
function Assert-RejectedUpdate($request,$reason){
    $before=@{}
    foreach($file in [IO.Directory]::GetFiles($storage,'*.json')){
        $before[$file]=[Convert]::ToBase64String([IO.File]::ReadAllBytes($file))
    }
    $reply=Invoke-ProfileFixture Update $request
    if($reply.ok -ne $false -or !$reply.error){throw "Expected rejection for $reason."}
    if([IO.Directory]::GetFiles($storage,'*.json').Length -ne $before.Count){throw "File count changed on $reason."}
    foreach($file in $before.Keys){
        if($before[$file] -cne [Convert]::ToBase64String([IO.File]::ReadAllBytes($file))){throw "File changed on $reason."}
    }
}
try{
    if($RemapOnly){
        $sandbox=$fixture
        try{
            $package=$sandbox.CreateSubdirectory('Original ECC')
            Copy-Item -LiteralPath "$Root\Modules" -Destination $package.FullName -Recurse
            foreach($relative in 'Desktop\ProfileBridge.ps1','Desktop\WorkerTiming.ps1','Config\DefaultProfileTemplates.json','Config\LaunchArgCatalog.json'){
                [void]$package.CreateSubdirectory((Split-Path $relative))
                [IO.File]::Copy("$Root\$relative","$($package.FullName)\$relative")
            }
            $old=$sandbox.CreateSubdirectory('Separate game')
            $profile=@{GameName='Imported';Prefix='IMP';FolderPath=$old.FullName;Executable='server.exe';RconHost='192.0.2.7';RconPort=27015;RconPassword='fixture-secret-rcon'}
            [IO.File]::WriteAllText("$($old.FullName)\server.exe",'fixture')
            $storage=$package.CreateSubdirectory('Profiles').FullName
            [IO.File]::WriteAllText("$storage\Imported.json",($profile|ConvertTo-Json))
            $Root=Join-Path $sandbox.FullName 'Moved ECC'
            $package.MoveTo($Root)
            $fixture=$package
            $storage=Join-Path $Root Profiles
            $list=Invoke-ProfileFixture List
            if(!$list.ok){throw $list.error}
            $row=$list.profiles[0]
            if($row.directory -ne $old.FullName -or $row.protocol -ne 'RCON'){throw 'Imported settings missing after relocation.'}
            $old.MoveTo((Join-Path $sandbox.FullName 'Moved game'))
            $edit=@{id=$row.id;prefix=$row.prefix;revision=$row.revision;changes=@{directory='\\invalid.example\game'}}
            Assert-RejectedUpdate $edit 'UNC directory'
            $edit.changes=@{directory=$old.FullName;address='127.0.0.1'}
            $reply=Invoke-ProfileFixture Update $edit
            if(!$reply.ok){throw $reply.error}
            $saved=Get-Content -LiteralPath "$storage\Imported.json" -Raw|ConvertFrom-Json
            $row=(Invoke-ProfileFixture List).profiles[0]
            if($saved.RconHost -ne '127.0.0.1' -or $saved.RconPort -ne 27015 -or $saved.RconPassword -cne $profile.RconPassword -or
               $saved.FolderPath -ne $old.FullName -or $row.directory -ne $old.FullName -or $row.address -ne $saved.RconHost){throw 'Imported remap failed on disk or reload.'}
            'Passed relocated bridge, separate game folder remap, UNC refusal and imported RCON address correction.'
        }finally{$fixture=$sandbox}
        return
    }
    if($ConfigOnly){
        $game=$fixture.CreateSubdirectory('Game files').FullName
        $storage=$fixture.CreateSubdirectory('Profiles').FullName
        $profile=Join-Path $storage 'Fixture.json'
        $config=Join-Path $game 'settings.json'
        [IO.File]::WriteAllText($profile,(@{Prefix='TMP';ConfigRoot=$game;GameName='Fixture'}|ConvertTo-Json))
        [IO.File]::WriteAllText($config,'{"mode":"original"}',[Text.Encoding]::Unicode)
        [IO.File]::WriteAllText((Join-Path $game 'private.bat'),'fixture')
        $body=@{prefix='TMP';profileRevision=(Get-FileHash $profile).Hash}
        $list=Invoke-ProfileFixture List $body -Config
        if(!$list.ok -or $list.files.Count -ne 1 -or $list.files[0].name -ne 'settings.json'){throw "Discovery failed. $($list.error)"}
        $body.fileId=$list.files[0].fileId
        $read=Invoke-ProfileFixture Read $body -Config
        if(!$read.ok -or $read.document.text -cne '{"mode":"original"}'){throw "Read failed. $($read.error)"}
        $body.revision=$read.document.revision
        $body.text='{"invalid":'
        if((Invoke-ProfileFixture Save $body -Config).ok -or (Get-FileHash $config).Hash -ne $body.revision){throw 'Malformed JSON was accepted.'}
        $body.text='{"mode":"新世界"}'
        $saved=Invoke-ProfileFixture Save $body -Config
        if(!$saved.ok -or [IO.File]::ReadAllText($config) -cne $body.text -or [IO.File]::ReadAllBytes($config)[0] -ne 255){throw "UTF-16 save failed. $($saved.error)"}
        $body.text='{}'
        if((Invoke-ProfileFixture Save $body -Config).ok){throw 'Stale file accepted.'}
        $body.revision=$saved.document.revision
        [IO.File]::AppendAllText($profile,' ')
        if((Invoke-ProfileFixture Save $body -Config).ok -or (Get-FileHash $config).Hash -ne $body.revision){throw 'Stale profile accepted.'}
        'Config tests passed for file selection, malformed JSON rejection, UTF-16, stale document and changed profile.'
        return
    }
    $catalog=Get-Content -LiteralPath "$Root\Config\DefaultProfileTemplates.json" -Raw|ConvertFrom-Json -AsHashtable
    $defaults=Invoke-ProfileFixture Defaults
    if(!$defaults.ok){throw $defaults.error}
    $folder=$fixture.CreateSubdirectory('Game files').FullName
    $storage=Join-Path $fixture.FullName Profiles
    $created=0
    $legacy=@(
        @{Prefix='TR';id='terraria';Executable='TerrariaServer.exe';SaveWaitSeconds=15;StdinSave='save'}
        @{Prefix='RS';id='rust';Executable='RustDedicated.exe';SaveWaitSeconds=15;StdinSave='server.save'}
        @{Prefix='ARK';id='ark';Executable='ShooterGameServer.exe';SaveWaitSeconds=20;StdinSave=''}
    )
    foreach($template in (@($catalog.Values)+$legacy)){
        $d=$defaults.profiles|Where-Object prefix -EQ $template.Prefix
        if(!$d){throw "Missing template $($template.Prefix)"}
        $d.directory=$folder
        # The wizard leaves private template arguments on the worker.
        if(!$d.Contains('args')){$d.args='';$d.overrideArgs=$false}
        $fallback=@{config='';launch='Managed copy';protocol='Console';remote='';address='127.0.0.1';port=25565;save=5;restart=360;warning=5;poll=5;cpu=90;memory=90;retries=3;auto=$true;boot=$false;backup=$true;drain=$true;monitor=$true;readback=$true;waiting=$false}
        foreach($key in $fallback.Keys){if(!$d.Contains($key)){$d[$key]=$fallback[$key]}}
        $d.profile="Example $($d.prefix)"
        $d.capacity=33
        if(!$d.executable){$d.executable='test.exe'}
        [IO.File]::WriteAllText("$folder\test.exe",'fixture')
        $result=Invoke-ProfileFixture Create $d
        if(!$result.ok){throw "$($d.id) failed. $($result.error)"}
        $saved=Get-Content -LiteralPath "$storage\Example_$($d.prefix).json" -Raw|ConvertFrom-Json -AsHashtable
        if($saved.SaveWaitSeconds -ne $template.SaveWaitSeconds){throw "Save delay mismatch $($d.id)"}
        if($template.id){
            if($d.id -ne $template.id -or $saved.Executable -ne $template.Executable -or $saved.StdinSaveCommand -ne $template.StdinSave){throw "Legacy defaults mismatch $($d.id) $($saved.Executable) $($saved.StdinSaveCommand)"}
            if($d.id -eq 'rust' -and $saved.LaunchArgs -ne '-logFile logs/RustDedicated.log'){throw 'Lost Rust log arguments'}
        }
        foreach($key in $template.Commands.Keys){
            if(!$saved.Commands.Contains($key)){throw "Missing default command $key for $($d.id)"}
        }
        $created++
    }
    $d.profile='Other name'
    if((Invoke-ProfileFixture Create $d).ok){throw 'Accepted duplicate prefix'}
    $d.prefix='OTHER'
    $d.profile='Example MC'
    if((Invoke-ProfileFixture Create $d).ok){throw 'Accepted filename collision'}
    $loaded=Invoke-ProfileFixture List
    foreach($item in $legacy){
        if(($loaded.profiles|Where-Object prefix -EQ $item.Prefix).id -ne $item.id){throw "Lost game identity $($item.id)"}
    }
    if(!$loaded.ok -or $loaded.profiles.Count -ne $created -or @($loaded.profiles|Where-Object capacity -NE 33).Count){throw "Reload mismatch. $($loaded.error)"}
    "Passed $created templates, command keys, save delays, overrides, collisions and fresh-process reload."

    # Keep filename and identifiers stable while changing a display name and settings.
    $mc=$loaded.profiles|Where-Object prefix -EQ MC
    if(!$mc.revision){throw 'Missing revision on load.'}
    $edit=@{id=$mc.id;prefix=$mc.prefix;revision=$mc.revision;changes=@{profile='Café MC';capacity=49;auto=$false;priority='High';args='-Xmx4G -jar server.jar nogui'}}
    $advanced=@{RestProtocol='https';RestPollOnlyWhenRunning=$false;BlockStartIfRamPercentUsed=89.5;BlockStartIfFreeRamBelowGB=2.25;StartupTimeoutSeconds=751;BackupDir=$folder;LogStrategy='ValheimUserFolder'}
    $advanced.GracefulStopSeconds=245
    $edit.changes+=$advanced
    $response=Invoke-ProfileFixture Update $edit
    if(!$response.ok){throw "Edit rejected. $($response.error)"}
    if(!$response.profile.revision -or $response.profile.revision -ceq $mc.revision){throw 'Missing new revision after save.'}
    $disk=Get-Content -LiteralPath "$storage\Example_MC.json" -Raw|ConvertFrom-Json -AsHashtable
    if($disk.GameName -cne $edit.changes.profile -or $disk.Prefix -cne 'MC' -or $disk.ProcessPriority -ne 'High' -or
        $disk.EnableAutoRestart -ne $false -or $disk.LaunchArgs -cne $edit.changes.args -or $disk.EccDesktop.capacity -ne 49){
        throw 'Native profile fields or desktop settings not committed.'
    }
    $edit.changes=@{capacity=50}
    Assert-RejectedUpdate $edit 'stale save'
    $edit.revision=$response.profile.revision
    $edit.changes=@{capacity=0}
    Assert-RejectedUpdate $edit 'invalid capacity'
    $edit.changes=@{GracefulStopSeconds=9}
    Assert-RejectedUpdate $edit 'short shutdown timeout'
    $edit.changes=@{GracefulStopSeconds=481}
    Assert-RejectedUpdate $edit 'long shutdown timeout'
    $edit.changes=@{RconPassword='disallowed'}
    Assert-RejectedUpdate $edit 'unapproved field'

    # Construct an imported profile locally. Neither credentials nor launcher text may reach the UI.
    $legacyFile="$storage\Example_PZ.json"
    $legacy=Get-Content -LiteralPath $legacyFile -Raw|ConvertFrom-Json -AsHashtable
    [void]$legacy.Remove('EccDesktop')
    $legacy.RconPassword='fixture-secret-rcon'
    $legacy.LaunchArgs='-auth fixture-secret-import'
    $legacy.FutureOption=@{Items=@('single');Enabled=$true}
    [IO.File]::WriteAllText($legacyFile,($legacy|ConvertTo-Json -Depth 30))
    $restart=Invoke-ProfileFixture List
    $mc=$restart.profiles|Where-Object prefix -EQ MC
    if(!$restart.ok -or $restart.profiles.Count -ne $created -or $mc.revision -cne $edit.revision){throw 'Saved revision or library changed on restart.'}
    foreach($key in $advanced.Keys){
        if(!$mc.Contains($key) -or $disk[$key] -cne $advanced[$key] -or $mc[$key] -cne $advanced[$key]){throw "Advanced field mismatch $key"}
    }
    foreach($key in 'profile','capacity','auto','priority','args'){
        if($mc[$key] -cne $response.profile[$key]){throw "Saved $key mismatch on restart."}
    }
    $pz=$restart.profiles|Where-Object prefix -EQ PZ
    $legacyEdit=@{id=$pz.id;prefix=$pz.prefix;revision=$pz.revision;changes=@{capacity=24}}
    $response=Invoke-ProfileFixture Update $legacyEdit
    if(!$response.ok){throw "Imported profile edit rejected. $($response.error)"}
    $after=Get-Content -LiteralPath $legacyFile -Raw|ConvertFrom-Json -AsHashtable
    if($after.RconPassword -cne $legacy.RconPassword -or $after.LaunchArgs -cne $legacy.LaunchArgs -or
        $after.FutureOption.Items -isnot [array] -or $after.FutureOption.Items[0] -cne 'single' -or
        !$after.FutureOption.Enabled -or $after.EccDesktop.capacity -ne 24){throw 'Imported settings lost or edit not saved.'}
    foreach($command in $legacy.Commands.Keys){
        if(!$after.Commands.Contains($command)){throw "Lost existing command $command."}
    }
    $legacyEdit.revision=$response.profile.revision
    $legacyEdit.changes=@{capacity=25}
    [IO.File]::AppendAllText($legacyFile," ")
    Assert-RejectedUpdate $legacyEdit 'external modification'
    'Passed persistent edits, imported data preservation, redaction, invalid input and revision conflicts.'
}finally{$fixture.Delete($true)}
