# Disposable worker regression. No ECC data or installed game folders are read.
$ErrorActionPreference='Stop'
$test=Join-Path $PSScriptRoot ('Host\obj\phase8-config-'+[guid]::NewGuid().ToString('N'))
if($PSScriptRoot -notmatch '^C:\\'){throw 'Use desktop fixtures only.'}
for($dir=$test;$dir;$dir=Split-Path $dir){
    if((Test-Path -LiteralPath $dir) -and ([IO.File]::GetAttributes($dir) -band [IO.FileAttributes]::ReparsePoint)){throw 'Redirected test path'}
}
$utf8=[Text.UTF8Encoding]::new($false)
$game=Join-Path $test 'Sample Game'
$file=Join-Path $game 'server.properties'
$profile=Join-Path $test 'Profiles\Sample.json'
[void][IO.Directory]::CreateDirectory($game)
[void][IO.Directory]::CreateDirectory((Split-Path $profile))
$def=@{GameName='Minecraft';KnownGame='Minecraft';Prefix='TEST';ConfigRoot=$game;FolderPath=$game}
[IO.File]::WriteAllText($profile,($def|ConvertTo-Json),$utf8)
$base=@{prefix='TEST';profileRevision=(Get-FileHash $profile).Hash}
$original="max-players=8`r`nsecret=FIXTURE_HIDDEN`n"
[IO.File]::WriteAllText($file,$original,$utf8)
$initial=(Get-FileHash $file).Hash
$script:worker=$null
function Start-ConfigFixture {
    $info=[Diagnostics.ProcessStartInfo]::new()
    $info.FileName=Join-Path ([Environment]::SystemDirectory) 'WindowsPowerShell\v1.0\powershell.exe'
    $info.Arguments='-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "'+$test+'\Desktop\ConfigBridge.ps1" -Action Session -Root "'+$test+'"'
    $info.UseShellExecute=$false
    $info.WorkingDirectory=$test
    $info.EnvironmentVariables.Remove('PSModulePath')
    foreach($key in 'TEMP','TMP','TMPDIR'){$info.EnvironmentVariables[$key]="$test\Requirements\Temp"}
    $info.CreateNoWindow=$true
    $info.RedirectStandardInput=$info.RedirectStandardOutput=$true
    $info.StandardOutputEncoding=$utf8
    $script:worker=[Diagnostics.Process]::Start($info)
    if(!($script:worker.StandardOutput.ReadLine()|ConvertFrom-Json).ok){throw 'Worker startup failed'}
}
function Stop-ConfigFixture {
    if($script:worker){
        $script:worker.StandardInput.Close()
        if(!$script:worker.WaitForExit(5000)){throw 'Worker did not exit'}
        $script:worker.Dispose()
        $script:worker=$null
    }
}
function Invoke-ConfigFixture($op,$payload=@{},[switch]$Reject){
    $msg=ConvertTo-Json ($base+$payload) -Compress -Depth 8
    $bytes=$utf8.GetBytes($op+"`t"+$msg+"`n")
    $worker.StandardInput.BaseStream.Write($bytes,0,$bytes.Length)
    $worker.StandardInput.BaseStream.Flush()
    $line=$worker.StandardOutput.ReadLine()
    if(!$line){throw "No reply to $op"}
    if(($Reject -or $op -in 'Preview','History') -and ($line -match 'FIXTURE_HIDDEN|server.properties|Sample Game|private value|password=')){throw "Private data in $op"}
    $reply=$line|ConvertFrom-Json
    if($op -in 'Preview','Revert'){
        if(!$Reject -or $reply.ok -ne $false -or $reply.error -notmatch 'change details' -or $reply.work.OpenConfig){throw "Retired $op reached the editor"}
        return
    }
    if($reply.workerMs -le 0 -or $reply.setupMs -le 0 -or !$reply.work){throw "Missing timings for $op"}
    if($reply.work.OpenConfig -and $reply.work.OpenConfig.errors -ne [int]$Reject.IsPresent){throw "Worker error counter for $op ($($reply.error)) at $((Get-PSCallStack)[1].ScriptLineNumber)"}
    if($Reject){if($reply.ok){throw "Unexpected success for $op"};return}
    if(!$reply.ok){throw "$op failed: $($reply.error)"}
    if($op -eq 'List'){return $reply.files}
    return $reply.document
}
try{
    foreach($folder in 'Desktop','Modules','Requirements\Temp'){[void][IO.Directory]::CreateDirectory("$test\$folder")}
    foreach($fileName in 'WorkerTiming.ps1','ConfigBridge.ps1','LocalGuards.ps1','Credentials.ps1','ManagedLauncher.ps1'){[IO.File]::Copy("$PSScriptRoot\$fileName","$test\Desktop\$fileName")}
    foreach($fileName in 'ConfigDocuments.psm1','ConfigFiles.cs','Diagnostics.cs','Diagnostics.psm1','Operations.cs','Operations.psm1','UiTheme.cs','UiTheme.psm1','DiagnosticPolicy.psm1'){
        [IO.File]::Copy("$PSScriptRoot\..\Modules\$fileName","$test\Modules\$fileName")
    }
    Start-ConfigFixture
    $base.fileId=(Invoke-ConfigFixture List).fileId
    $doc=Invoke-ConfigFixture Read
    if(!$doc.revision -or $doc.revision -eq $initial -or $doc.text -cne $original -or $doc.eol -ne 'Mixed'){throw 'Initial revision'}
    $base.revision=$doc.revision
    [IO.File]::WriteAllText((Join-Path $test 'Config'),'blocked history directory',$utf8)
    Invoke-ConfigFixture Save @{text='blocked'} -Reject
    if((Get-FileHash $file).Hash -ne $initial){throw 'Saved without writable history'}
    [IO.File]::Delete((Join-Path $test 'Config'))
    $next=Invoke-ConfigFixture Save @{text=$doc.text.Replace('=8','=12')}
    Invoke-ConfigFixture Save @{text='stale'} -Reject
    $base.revision=$next.revision
    Stop-ConfigFixture
    # The game folder is an external profile setting. Move the ECC data and
    # reconnect the fixture to its moved game, without editing the history.
    $moved=$test+' moved'
    if((Split-Path (Resolve-Path -LiteralPath $test).ProviderPath) -ne (Join-Path $PSScriptRoot 'Host\obj') -or
       (Split-Path $test -Leaf) -notmatch '^phase8-config-[a-f0-9]{32}$' -or (Test-Path -LiteralPath $moved)){throw 'Unexpected move destination'}
    [IO.Directory]::Move($test,$moved)
    $test=$moved
    $game=Join-Path $test 'Sample Game'
    $file=Join-Path $game 'server.properties'
    $profile=Join-Path $test 'Profiles\Sample.json'
    $def.ConfigRoot=$def.FolderPath=$game
    [IO.File]::WriteAllText($profile,($def|ConvertTo-Json),$utf8)
    $base.profileRevision=(Get-FileHash $profile).Hash
    if($next.backup -or (Get-ChildItem $game -Filter '*.bak')){throw 'Server config was backed up'}
    # Seed pre-policy recovery data independently. Current saves must never create it.
    $audit=Get-ChildItem "$test/Config/History" -Recurse -Filter '*.audit'
    $legacyId=[guid]::NewGuid().ToString('N')
    $next.backup="$file.ecc-$legacyId.bak"
    [IO.File]::WriteAllText($next.backup,$original,$utf8)
    [IO.File]::Move($audit.FullName,(Join-Path $audit.DirectoryName "$legacyId.history"))
    Start-ConfigFixture
    $base.fileId=(Invoke-ConfigFixture List).fileId
    Invoke-ConfigFixture History -Reject
    $base.revision=$next.revision=(Invoke-ConfigFixture Read).revision
    $nextHash=(Get-FileHash $file).Hash
    $history=Invoke-ConfigFixture History
    if($history.items.Count -ne 1 -or $history.items[0].reason -ne 'Raw edit'){throw 'History missing across worker restart'}
    $item=@{historyId=$history.items[0].id}
    if($history.items[0].canRestore -ne $false){throw 'Legacy copy offered as restorable'}
    Invoke-ConfigFixture Preview $item -Reject
    $confirm=$item+@{target=$initial;confirm=$true}
    Invoke-ConfigFixture Revert ($item+@{target=@();confirm=$true}) -Reject
    Invoke-ConfigFixture Revert ($confirm+@{lanActor=''}) -Reject
    Invoke-ConfigFixture Save @{text='invalid actor';lanActor=@('someone')} -Reject
    $base.revision=@()
    Invoke-ConfigFixture Preview $item -Reject
    $base.revision=$next.revision
    $meta=(Get-ChildItem -LiteralPath "$test/Config/History" -Recurse -Filter '*.history')[0].FullName
    $metadata=[IO.File]::ReadAllText($meta)
    [IO.File]::WriteAllText($meta,($metadata -replace '[0-9]{4}-[0-9]{2}-[0-9]{2}T','2025-02-31T'),$utf8)
    if((Invoke-ConfigFixture History).skipped -ne 1){throw 'Impossible history timestamp was accepted'}
    [IO.File]::WriteAllText($meta,$metadata.Replace($history.items[0].summary,'private value'),$utf8)
    if((Invoke-ConfigFixture History).skipped -ne 1){throw 'Untrusted summary was accepted'}
    Invoke-ConfigFixture Revert $confirm -Reject
    [IO.File]::WriteAllText($meta,$metadata,$utf8)
    $profileText=[IO.File]::ReadAllText($profile)
    [IO.File]::AppendAllText($profile,' ',$utf8)
    Invoke-ConfigFixture Save @{text='stale profile'} -Reject
    Invoke-ConfigFixture Revert $confirm -Reject
    [IO.File]::WriteAllText($profile,$profileText,$utf8)
    Invoke-ConfigFixture Revert $item -Reject
    Invoke-ConfigFixture Preview @{historyId='..\bad'} -Reject
    Invoke-ConfigFixture Revert ($confirm+@{lanActor='user'}) -Reject
    [IO.File]::AppendAllText($file,'external',$utf8)
    Invoke-ConfigFixture Revert $confirm -Reject
    if(![IO.File]::ReadAllText($file).EndsWith('external')){throw 'External change overwritten'}
    [IO.File]::WriteAllText($file,$next.text,$utf8)
    $locked=[IO.File]::Open($file,'Open','Read','Read')
    try{
        Invoke-ConfigFixture Save @{text='locked'} -Reject
        Invoke-ConfigFixture Revert $confirm -Reject
    }finally{$locked.Dispose()}
    if((Invoke-ConfigFixture History).items.Count -ne 1){throw 'Failed write published a revision'}
    if((Get-FileHash $file).Hash -ne $nextHash){throw 'Failed restore changed disk'}
    $sibling=Join-Path $test 'Profiles\Other.json'
    $second=$def.Clone()
    $second.Prefix='OTHER'
    [IO.File]::WriteAllText($sibling,($second|ConvertTo-Json),$utf8)
    $review=$confirm+@{activeOwners=@('OTHER')}
    Invoke-ConfigFixture Revert $review -Reject
    Invoke-ConfigFixture Save @{text='shared'} -Reject
    if((Get-FileHash $file).Hash -ne $nextHash){throw 'Shared config changed during a running sibling session'}
    $second.ConfigRoot=$second.FolderPath=[IO.Directory]::CreateDirectory((Join-Path $test 'Other game')).FullName
    [IO.File]::WriteAllText((Join-Path $second.ConfigRoot 'server.properties'),'independent',$utf8)
    [IO.File]::WriteAllText($sibling,($second|ConvertTo-Json),$utf8)
    Invoke-ConfigFixture Revert $review -Reject
    if((Get-FileHash $file).Hash -ne $nextHash -or (Get-FileHash $next.backup).Hash -ne $initial){throw 'Retired restore changed files'}
    if((Invoke-ConfigFixture History).items.Count -ne 1){throw 'Restore published a record'}
    [IO.File]::AppendAllText($next.backup,'changed',$utf8)
    Invoke-ConfigFixture Preview $item -Reject
    $base.revision=(Invoke-ConfigFixture Save @{text=$next.text.Replace('=12','=24');lanActor='fixture.owner'}).revision
    if('LAN fixture.owner' -notin (Invoke-ConfigFixture History).items.actor){throw 'No LAN attribution'}
    $liveDoc=Invoke-ConfigFixture Read
    $fields=(Invoke-ConfigFixture Parse @{text=$liveDoc.text}).fields
    $change=@{id=($fields|Where-Object key -eq 'max-players').id;value='28'}
    $generated=Invoke-ConfigFixture Save @{text=$liveDoc.text;changes=@($change)}
    if($generated.text -cne $liveDoc.text.Replace('=24','=28')){throw 'Generated save altered untouched text'}
    $base.revision=$generated.revision
    $gen=(Invoke-ConfigFixture History).items|Where-Object reason -eq 'Generated edit'
    if($gen.summary -cne 'Only line 1 changed. Values hidden.'){throw 'Wrong generated diff'}
    if($gen.canRestore -or $generated.backup){throw 'Unexpected generated backup'}
    Invoke-ConfigFixture Revert @{historyId=$gen.id;target=$liveDoc.revision;confirm=$true} -Reject

    $large=Join-Path $game 'large.ini'
    $largeText=("# comment padding`n"*9000)+"password=FIXTURE_HIDDEN"
    [IO.File]::WriteAllText($large,$largeText,[Text.Encoding]::Unicode)
    $base.fileId=((Invoke-ConfigFixture List)|Where-Object name -eq 'large.ini').fileId
    $base.revision=(Invoke-ConfigFixture Read).revision
    Invoke-ConfigFixture Parse @{text=$largeText} -Reject
    Invoke-ConfigFixture Save @{text=('x'*524288)} -Reject
    $largeSave=Invoke-ConfigFixture Save @{text=$largeText.Replace('FIXTURE_HIDDEN','private value')}
    $base.revision=$largeSave.revision
    $largeItem=(Invoke-ConfigFixture History).items[0]
    if($largeItem.canRestore -or $largeItem.summary -notmatch 'First change at line 9001\.'){throw 'Wrong large diff'}
    Invoke-ConfigFixture Preview @{historyId=$largeItem.id} -Reject
    if($largeSave.backup -or [IO.File]::ReadAllText($large) -cne $largeText.Replace('FIXTURE_HIDDEN','private value') -or (Invoke-ConfigFixture Read).revision -ne $largeSave.revision){throw 'Unexpected large recovery data'}
    foreach($f in Get-ChildItem "$test/Config/History" -Recurse -File){
        if($f.Extension -notin '.history','.audit' -or [IO.File]::ReadAllText($f.FullName) -match 'FIXTURE_HIDDEN|server.properties|Sample Game|password=|private value'){throw 'Unsafe index'}
    }
    $json=Join-Path $game 'test.json'
    [IO.File]::WriteAllText($json,'{bad',$utf8)
    $base.fileId=((Invoke-ConfigFixture List)|Where-Object name -eq 'test.json').fileId
    $base.revision=(Invoke-ConfigFixture Read).revision
    $ok=Invoke-ConfigFixture Save @{text='{"valid":true}'}
    $base.revision=$ok.revision
    $bad=(Invoke-ConfigFixture History).items[0]
    Invoke-ConfigFixture Preview @{historyId=$bad.id} -Reject
    if([IO.File]::ReadAllText($json) -cne '{"valid":true}' -or (Invoke-ConfigFixture Read).revision -ne $ok.revision){throw 'JSON changed'}
    # Exercise the shared worker with every game family and distinct edition.
    # No game or provider is started. A legacy user backup must stay untouched.
    $families=[ordered]@{mc='Minecraft';bed='Minecraft';pz='ProjectZomboid';vh='Valheim';hy='Hytale';pw='Palworld';sf='Satisfactory';dz='7DaysToDie';spt='SPT';terraria='Terraria';rust='Rust';ase='Ark';asa='Ark';custom=''}
    foreach($id in $families.Keys){
        $folder=[IO.Directory]::CreateDirectory("$test\Games\$id").FullName
        $leaf=switch($id){pz {'servertest.ini'} dz {'serverconfig.xml'} default {'settings.ini'}}
        $target=Join-Path $folder $leaf
        $content=if($id -eq 'dz'){'<ServerSettings><property name="flag" value="1"/></ServerSettings>'}else{'flag=1'}
        $content+=[Environment]::NewLine
        $edited=$content.Replace('1','2')
        $keep="$target.bak"
        [IO.File]::WriteAllText($keep,'user managed',$utf8)
        [IO.File]::WriteAllText($target,$content,$utf8)
        $def.ConfigRoot=$def.FolderPath=$folder
        $def.GameName=$id
        $def.KnownGame=$families[$id]
        $def.EditionId=$id
        [IO.File]::WriteAllText($profile,($def|ConvertTo-Json),$utf8)
        $base=@{prefix='TEST';profileRevision=(Get-FileHash $profile).Hash}
        $base.fileId=(Invoke-ConfigFixture List).fileId
        $base.revision=(Invoke-ConfigFixture Read).revision
        $updated=Invoke-ConfigFixture Save @{text=$edited}
        if($updated.backup -or $updated.revision -ne (Invoke-ConfigFixture Read).revision -or
           [IO.File]::ReadAllText($target) -cne $edited -or [IO.File]::ReadAllText($keep) -cne 'user managed' -or
           [IO.Directory]::GetFileSystemEntries($folder).Length -ne 2){throw "Unexpected server files for $id"}
        $base.revision=$updated.revision
        $log=Invoke-ConfigFixture History
        if($log.items.Count -ne 1 -or $log.items[0].canRestore){throw "Incorrect change history for $id"}
    }
    "PASS $($families.Count) server config cases, no additional files, existing backups unchanged"
    'PASS moved config history, redaction, actor, conflict checks, failed write, legacy restore refused, metadata-only saves, tamper and syntax validation'
    'PASS generated and large UTF-16 edits, stale profile, invalid actors, blocked index, rejected malformed data and worker error timings'
}finally{
    Stop-ConfigFixture
    $resolved=(Resolve-Path -LiteralPath $test).ProviderPath
    if((Split-Path $resolved) -ne (Join-Path $PSScriptRoot 'Host\obj') -or (Split-Path $resolved -Leaf) -notmatch '^phase8-config-[a-f0-9]{32}( moved)?$'){throw 'Unexpected config fixture path'}
    if((Get-Item -LiteralPath $resolved).Attributes -band [IO.FileAttributes]::ReparsePoint -or
       (Get-ChildItem -LiteralPath $resolved -Force -Recurse -Attributes ReparsePoint)){throw 'Redirected fixture cleanup path'}
    Remove-Item -LiteralPath $resolved -Recurse -Force
}
