# Disposable fixtures only. No server, external services or saved profiles.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1"
. "$PSScriptRoot\LocalGuards.ps1"
. "$PSScriptRoot\ModStaging.ps1"
. "$PSScriptRoot\ModTransaction.ps1"
$obj=LocalPath "$PSScriptRoot\Host\obj"
$fixture=LocalPath "$obj\mod-tx-$([guid]::NewGuid().ToString('N'))"
$base="$fixture\A"
$game="$base\Games\Example"
$mods="$game\mods"
$script:events=[Collections.Generic.List[string]]::new()
$script:rejects=0
function Assert-Blocked($Action,$Reason){
    try{$null=& $Action}
    catch{
        if($_.Exception.Message -notmatch $Reason){throw}
        $script:rejects++
        return
    }
    throw "Allowed invalid action for expected $Reason"
}
function Add-Package($Name,$Content){
    [IO.File]::WriteAllText("$base\source",$Content)
    $stageDir="$base\Requirements\GameWork\ModStaging\$([guid]::NewGuid().ToString('N'))"
    Invoke-EccModStage -EccRoot $base -StageRoot $stageDir -Source "$base\source" -RelativePath $Name
}
function Assert-Original{
    if([IO.File]::ReadAllText("$mods\one.jar") -cne 'old' -or [IO.File]::Exists("$mods\two.jar")){throw 'Incomplete rollback'}
}
$null=[IO.Directory]::CreateDirectory($mods)
try{
    $a=Add-Package 'one.jar' 'new'
    $b=Add-Package 'two.jar' 'dependency'
    [IO.File]::WriteAllText("$mods\one.jar",'old')
    $params=@{EccRoot=$base;GameRoot=$game;Kind='Minecraft';Prefix='MC';Revision=('A'*64)
        Trace={param($level,$message,$elapsed) $script:events.Add("$level $message")}}
    $ok={$true}
    $hash=Get-EccModHash "$mods\one.jar"
    $plan=@{Stage=@($a,$b);Expected=@{'one.jar'=$hash}}
    Assert-Blocked {Invoke-EccModTransaction @params @plan} 'Stop the server'
    Assert-Blocked {Invoke-EccModTransaction @params @plan -CanApply {'yes'}} 'Stop the server'
    $script:checks=0
    Assert-Blocked {Invoke-EccModTransaction @params @plan -CanApply {$script:checks++;$script:checks -eq 1}} 'Stop the server'
    Assert-Blocked {Invoke-EccModTransaction @params @plan -CanApply $ok -AvailableBytes 1} 'Insufficient'
    Assert-Blocked {Invoke-EccModTransaction @params -Stage $a -CanApply $ok} 'unmanaged'
    Assert-Blocked {Invoke-EccModTransaction @params -Stage $b,$b -CanApply $ok} 'Duplicate'
    Assert-Blocked {Invoke-EccModTransaction @params -Stage (Add-Package 'unsafe.exe' 'fixture') -CanApply $ok} 'destination'
    Assert-Blocked {Get-EccModTarget $base "$base\Requirements" Minecraft} 'dedicated'
    Assert-Blocked {Get-EccModTarget $base $base SptServer} 'dedicated'
    $lock=[IO.File]::Open("$base\Requirements\GameWork\Mods\MC\.lock",'Open','ReadWrite','None')
    try{Assert-Blocked {Invoke-EccModTransaction @params @plan -CanApply $ok} 'file access'}finally{$lock.Dispose()}
    $script:cancel=$false
    Assert-Blocked {Invoke-EccModTransaction @params @plan -CanApply $ok -Progress {$script:cancel=$true} -Cancelled {$script:cancel}} 'cancel'
    Assert-Original
    $tamper={param($n) if($n -eq 1){[IO.File]::WriteAllText("$($b.StageRoot)\two.jar",'changed')}}
    Assert-Blocked {Invoke-EccModTransaction @params @plan -CanApply $ok -Progress $tamper} 'contents changed'
    Assert-Original
    Assert-Blocked {Invoke-EccModTransaction @params @plan -CanApply $ok} 'Staged mod verification'
    [IO.File]::WriteAllText("$($b.StageRoot)\two.jar",'dependency')
    $script:cancel=$false
    Assert-Blocked {Invoke-EccModTransaction @params @plan -CanApply $ok -Progress {param($n) $script:cancel=$n -eq 2} -Cancelled {$script:cancel}} 'cancel'
    Assert-Original
    $spt=$params.Clone()
    $spt.Kind='SptServer'
    $spt.Prefix='SPT'
    $package=Add-Package 'user/mods/Test/package.json' '{}'
    $badCopy={
        if([IO.Directory]::GetDirectories("$game\user",'.ecc-stage-*').Count){throw 'Server-side staging detected.'}
        [IO.File]::WriteAllText("$game\user\mods\Test\unrelated.txt",'other')
    }
    Assert-Blocked {Invoke-EccModTransaction @spt -Stage $package -CanApply $ok -Progress $badCopy} 'staging contents changed'
    if([IO.File]::Exists("$game\user\mods\Test\package.json") -or
        [IO.File]::ReadAllText("$game\user\mods\Test\unrelated.txt") -ne 'other'){throw 'Partial SPT publication or concurrent file lost'}
    [IO.File]::Delete("$game\user\mods\Test\unrelated.txt")
    [IO.Directory]::Delete("$game\user\mods\Test")
    $new=Invoke-EccModTransaction @spt -Stage $package -CanApply $ok
    Invoke-EccModTransaction @spt -RestoreId $new.Id -ReceiptHash $new.ReceiptHash -CanApply $ok
    if([IO.Directory]::Exists("$game\user\mods\Test")){throw 'SPT restore left an empty mod folder'}
    $null=Invoke-EccModTransaction @spt -Stage $package -CanApply $ok
    $pz=$params.Clone()
    $pz.Kind='ProjectZomboid'
    $pz.Prefix='PZ'
    $null=[IO.Directory]::CreateDirectory("$mods\Local")
    [IO.File]::WriteAllText("$mods\Local\settings.ini",'custom')
    $out=Invoke-EccModTransaction @pz -CanApply $ok -Stage (Add-Package 'Local/settings.ini' 'defaults'),(Add-Package 'Local/mod.info' 'example')
    if($out.ConfigsPreserved -ne 1 -or [IO.File]::ReadAllText("$mods\Local\settings.ini") -cne 'custom'){throw 'Config overwritten'}
    $change=Invoke-EccModTransaction @params @plan -CanApply $ok
    if(!$change.RestartRequired -or $change.Files -ne 2 -or [IO.File]::ReadAllText("$mods\one.jar") -cne 'new'){throw 'Incomplete commit'}
    # Move the entire application and game together before using the receipt.
    [IO.Directory]::Move($base,"$fixture\B")
    $base="$fixture\B"
    $params.EccRoot=$base
    $params.GameRoot="$base\Games\Example"
    $mods="$($params.GameRoot)\mods"
    $backup="$base\Requirements\GameWork\Mods\MC\$($change.Id)"
    if([IO.File]::ReadAllText("$backup\receipt.json") -match ':\\\\'){throw 'Absolute path in receipt'}
    $undo=@{RestoreId=$change.Id;ReceiptHash=$change.ReceiptHash;CanApply=$ok}
    Assert-Blocked {Invoke-EccModTransaction @params @undo} 'No previous server files'
    if([IO.Directory]::GetFileSystemEntries($backup).Count -ne 1 -or [IO.Directory]::Exists("$base\Backups")){throw 'Automatic mod backup detected.'}
    # Emulate a pre-GameWork installation with synthetic old bytes. Its files
    # must remain readable, unmodified and outside the new history store.
    $store="$base\Requirements\GameWork\Mods\MC"
    $legacy="$base\Backups\Mods\MC"
    $index=Read-EccModIndex $store
    foreach($event in $index.Rows){$event.PSObject.Properties.Remove('NoRestore')}
    Save-EccModIndex $index
    $null=[IO.Directory]::CreateDirectory("$base\Backups\Mods")
    [IO.Directory]::Move($store,$legacy)
    $backup="$legacy\$($change.Id)"
    $null=[IO.Directory]::CreateDirectory("$backup\files")
    [IO.File]::WriteAllText("$backup\files\one.jar",'old')
    $oldLedger=Get-EccModHash "$legacy\history.dat"
    Assert-Blocked {Invoke-EccModTransaction @params -RestoreId $change.Id -ReceiptHash ('0'*64) -CanApply $ok} 'record changed'
    [IO.File]::WriteAllText("$mods\two.jar",'personal edit')
    Assert-Blocked {Invoke-EccModTransaction @params @undo} 'changed after'
    if([IO.File]::ReadAllText("$mods\one.jar") -cne 'new'){throw 'Partial restore despite conflict'}
    [IO.File]::WriteAllText("$mods\two.jar",'dependency')
    [IO.File]::WriteAllText("$backup\files\one.jar",'corrupt')
    Assert-Blocked {Invoke-EccModTransaction @params @undo} 'Backup verification'
    [IO.File]::WriteAllText("$backup\files\one.jar",'old')
    Invoke-EccModTransaction @params @undo
    Assert-Original
    if((Get-EccModHash "$legacy\history.dat") -ne $oldLedger -or ![IO.File]::Exists("$store\history.dat") -or
        [IO.File]::Exists("$store\$($change.Id)\files\one.jar")){throw 'Legacy data was overwritten or copied.'}
    foreach($level in 'DEBUG','CONTEXT','ERROR','PERF'){
        if(!($script:events -match "^$level ")){throw "Missing $level"}
    }
    if($script:events -match 'one.jar|personal edit|[A-Za-z]:\\'){throw 'Private details in diagnostics'}
    "PASS $script:rejects blocked or interrupted actions, moved-root restore, SPT reinstall, config preservation and four logging categories."
}finally{
    if([IO.Path]::GetDirectoryName($fixture) -eq $obj -and [IO.Path]::GetFileName($fixture) -match '^mod-tx-[a-f0-9]{32}$'){
        [IO.Directory]::Delete((LocalPath $fixture),$true)
    }
}
