# Disposable worker regression. No ECC data or installed game folders are read.
$ErrorActionPreference='Stop'
$test=Join-Path $PSScriptRoot ('Host\obj\phase8-config-'+[guid]::NewGuid().ToString('N'))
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
    $info.Arguments='-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "'+$PSScriptRoot+'\ConfigBridge.ps1" -Action Session -Root "'+$test+'"'
    $info.UseShellExecute=$false
    $info.WorkingDirectory=$test
    $info.EnvironmentVariables.Remove('PSModulePath')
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
    if($reply.workerMs -le 0 -or $reply.setupMs -le 0 -or !$reply.work){throw "Missing timings for $op"}
    if($reply.work.OpenConfig -and $reply.work.OpenConfig.errors -ne [int]$Reject.IsPresent){throw "Worker error counter for $op"}
    if($Reject){if($reply.ok){throw "Unexpected success for $op"};return}
    if(!$reply.ok){throw "$op failed: $($reply.error)"}
    if($op -eq 'List'){return $reply.files}
    return $reply.document
}
try{
    Start-ConfigFixture
    $base.fileId=(Invoke-ConfigFixture List).fileId
    $doc=Invoke-ConfigFixture Read
    if($doc.revision -ne $initial -or $doc.eol -ne 'Mixed'){throw 'Initial revision'}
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
    [IO.Directory]::Move($test,$moved)
    $test=$moved
    $game=Join-Path $test 'Sample Game'
    $file=Join-Path $game 'server.properties'
    $profile=Join-Path $test 'Profiles\Sample.json'
    $def.ConfigRoot=$def.FolderPath=$game
    [IO.File]::WriteAllText($profile,($def|ConvertTo-Json),$utf8)
    $base.profileRevision=(Get-FileHash $profile).Hash
    $next.backup=Join-Path $game (Split-Path $next.backup -Leaf)
    Start-ConfigFixture
    $base.fileId=(Invoke-ConfigFixture List).fileId
    $history=Invoke-ConfigFixture History
    if($history.items.Count -ne 1 -or $history.items[0].reason -ne 'Raw edit'){throw 'History missing across worker restart'}
    $item=@{historyId=$history.items[0].id}
    $preview=Invoke-ConfigFixture Preview $item
    if($preview.target -ne $initial -or $preview.summary -notmatch 'line 1'){throw 'Wrong restore preview'}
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
    if((Get-FileHash $file).Hash -ne $next.revision){throw 'Failed restore changed disk'}
    $sibling=Join-Path $test 'Profiles\Other.json'
    $second=$def.Clone()
    $second.Prefix='OTHER'
    [IO.File]::WriteAllText($sibling,($second|ConvertTo-Json),$utf8)
    $review=$confirm+@{activeOwners=@('OTHER')}
    Invoke-ConfigFixture Revert $review -Reject
    if((Get-FileHash $file).Hash -ne $next.revision){throw 'Shared config changed during a running sibling session'}
    $second.ConfigRoot=$second.FolderPath=[IO.Directory]::CreateDirectory((Join-Path $test 'Other game')).FullName
    [IO.File]::WriteAllText((Join-Path $second.ConfigRoot 'server.properties'),'independent',$utf8)
    [IO.File]::WriteAllText($sibling,($second|ConvertTo-Json),$utf8)
    $restore=Invoke-ConfigFixture Revert $review
    if($restore.revision -ne $initial -or (Get-FileHash $file).Hash -ne $initial){throw 'Recovery mismatch'}
    $base.revision=$initial
    $undo=(Invoke-ConfigFixture History).items|Where-Object reason -eq 'Restore'
    $redo=Invoke-ConfigFixture Revert @{historyId=$undo.id;target=$next.revision;confirm=$true}
    if($redo.revision -ne $next.revision){throw 'Undo restore mismatch'}
    $base.revision=$redo.revision
    [IO.File]::AppendAllText($next.backup,'changed',$utf8)
    Invoke-ConfigFixture Preview $item -Reject
    $null=Invoke-ConfigFixture Save @{text=$redo.text.Replace('=12','=24');lanActor='fixture.owner'}
    $base.revision=(Get-FileHash $file).Hash
    if('LAN fixture.owner' -notin (Invoke-ConfigFixture History).items.actor){throw 'No LAN attribution'}
    $liveDoc=Invoke-ConfigFixture Read
    $fields=(Invoke-ConfigFixture Parse @{text=$liveDoc.text}).fields
    $change=@{id=($fields|Where-Object key -eq 'max-players').id;value='28'}
    $generated=Invoke-ConfigFixture Save @{text=$liveDoc.text;changes=@($change)}
    if($generated.text -cne $liveDoc.text.Replace('=24','=28')){throw 'Generated save altered untouched text'}
    $base.revision=$generated.revision
    $gen=(Invoke-ConfigFixture History).items|Where-Object reason -eq 'Generated edit'
    if($gen.summary -cne 'Only line 1 changed. Values hidden.'){throw 'Wrong generated diff'}
    $undoGenerated=Invoke-ConfigFixture Revert @{historyId=$gen.id;target=$liveDoc.revision;confirm=$true}
    if($undoGenerated.revision -ne $liveDoc.revision){throw 'Generated rollback failed'}
    $large=Join-Path $game 'large.ini'
    $largeText=("# comment padding`n"*9000)+"password=FIXTURE_HIDDEN"
    [IO.File]::WriteAllText($large,$largeText,[Text.Encoding]::Unicode)
    $base.fileId=((Invoke-ConfigFixture List)|Where-Object name -eq 'large.ini').fileId
    $base.revision=$largeHash=(Get-FileHash $large).Hash
    Invoke-ConfigFixture Parse @{text=$largeText} -Reject
    Invoke-ConfigFixture Save @{text=('x'*524288)} -Reject
    $largeSave=Invoke-ConfigFixture Save @{text=$largeText.Replace('FIXTURE_HIDDEN','private value')}
    $base.revision=$largeSave.revision
    $largeItem=(Invoke-ConfigFixture History).items[0]
    $check=Invoke-ConfigFixture Preview @{historyId=$largeItem.id}
    if($largeItem.summary -notmatch 'First change at line 9001\.' -or $check.summary -notmatch 'First change at line 9001\.'){throw 'Wrong large diff'}
    $restored=Invoke-ConfigFixture Revert @{historyId=$largeItem.id;target=$largeHash;confirm=$true}
    if($restored.revision -ne $largeHash -or (Get-FileHash $large).Hash -ne $largeHash){throw 'Large UTF-16 restore changed bytes'}
    foreach($f in Get-ChildItem "$test/Config/History" -Recurse -File){
        if($f.Extension -ne '.history' -or [IO.File]::ReadAllText($f.FullName) -match 'FIXTURE_HIDDEN|server.properties|Sample Game|password=|private value'){throw 'Unsafe index'}
    }
    $json=Join-Path $game 'test.json'
    [IO.File]::WriteAllText($json,'{bad',$utf8)
    $base.fileId=((Invoke-ConfigFixture List)|Where-Object name -eq 'test.json').fileId
    $base.revision=(Get-FileHash $json).Hash
    $ok=Invoke-ConfigFixture Save @{text='{"valid":true}'}
    $base.revision=$ok.revision
    $bad=(Invoke-ConfigFixture History).items[0]
    Invoke-ConfigFixture Preview @{historyId=$bad.id} -Reject
    if((Get-FileHash $json).Hash -ne $ok.revision){throw 'JSON changed'}
    'PASS moved config history, redaction, actor, conflict checks, cancellation, failed write, byte-identical restore, undo, tamper and syntax validation'
    'PASS generated and large UTF-16 edits, stale profile, invalid actors, blocked index, rejected malformed data and worker error timings'
}finally{
    Stop-ConfigFixture
    $resolved=(Resolve-Path -LiteralPath $test).ProviderPath
    if((Split-Path $resolved) -ne (Join-Path $PSScriptRoot 'Host\obj') -or (Split-Path $resolved -Leaf) -notmatch '^phase8-config-[a-f0-9]{32}( moved)?$'){throw 'Unexpected config fixture path'}
    Remove-Item -LiteralPath $resolved -Recurse -Force
}
