# A child worker exits between writes. Recovery must work without its memory,
# after a portable move and without accepting a caller-supplied receipt hash.
param([ValidateSet('Test','Interrupt','Recover')][string]$Mode='Test',[string]$Token)
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1"
. "$PSScriptRoot\LocalGuards.ps1"
. "$PSScriptRoot\ModStaging.ps1"
. "$PSScriptRoot\ModTransaction.ps1"
if($Mode -eq 'Test'){$Token=[guid]::NewGuid().ToString('N')}
if($Token -cnotmatch '\A[a-f0-9]{32}\z'){throw 'Invalid disposable fixture identifier.'}
$fixture=LocalPath "$PSScriptRoot\history9-$Token"
$base=if($Mode -eq 'Interrupt'){"$fixture\A"}else{"$fixture\B"}
$game="$base\Games\Example"
$mods="$game\mods"
$params=@{EccRoot=$base;GameRoot=$game;Prefix='MC';Kind='Minecraft';Revision=('B'*64)}
$ok={$true}
$script:blocked=0
$script:traceRows=[Collections.Generic.List[string]]::new()
$params.Trace={param($category,$message) $script:traceRows.Add("$category $message")}
function Assert-Refused($Action,$Pattern){
    try{$null=& $Action}
    catch{
        if($_.Exception.Message -notmatch $Pattern){throw}
        $script:blocked++
        return
    }
    throw "Expected a refusal matching $Pattern."
}
function New-SourcePackage([string]$Path,[string]$Text,[string]$Project='111',[string]$Release='1'){
    [IO.File]::WriteAllText("$base\input",$Text)
    $dir="$base\Requirements\GameWork\ModStaging\$([guid]::NewGuid().ToString('N'))"
    $package=Invoke-EccModStage -EccRoot $base -StageRoot $dir -Source "$base\input" -RelativePath $Path
    $package|Add-Member NoteProperty ProjectId $Project
    $package|Add-Member NoteProperty FileId $Release
    $package|Add-Member NoteProperty Name 'Local fixture'
    $package|Add-Member NoteProperty Required @('212','213')
    $package
}
if($Mode -eq 'Interrupt'){
    $params.Revision='A'*64
    $one=New-SourcePackage 'first.jar' 'one'
    $two=New-SourcePackage 'second.jar' 'two' '222'
    Invoke-EccModTransaction @params -Stage $one,$two -CanApply $ok -Progress {param($n) if($n -eq 1){exit 73}}
    throw 'Worker did not stop between writes.'
}
if($Mode -eq 'Recover'){
    $list=@(Get-EccModHistory @params)
    if($list.Count -ne 1 -or $list[0].Status -ne 'Interrupted' -or !$list[0].CanRestore){throw 'No interrupted transaction.'}
    Invoke-EccModTransaction @params -RestoreId $list[0].Id -CanApply $ok
    if([IO.File]::Exists("$mods\first.jar") -or (Get-EccModHistory @params).Status -ne 'Restored'){throw 'Cold recovery failed.'}
    exit 0
}
try{
    $null=[IO.Directory]::CreateDirectory("$fixture\A\Games\Example\mods")
    $engine=(Get-Process -Id $PID).Path
    & $engine -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $PSCommandPath -Mode Interrupt -Token $Token
    if($LASTEXITCODE -ne 73){throw 'The simulated interruption did not occur.'}
    [IO.Directory]::Move("$fixture\A",$base)
    if(![IO.File]::Exists("$mods\first.jar") -or [IO.File]::Exists("$mods\second.jar")){throw 'Expected exactly one published file.'}
    $pending=Get-EccModHistory @params
    $one=New-SourcePackage 'managed.jar' 'first'
    Assert-Refused {Invoke-EccModTransaction @params -CanApply $ok -Stage $one} 'interrupted'
    [IO.File]::WriteAllText("$mods\first.jar",'personal')
    Assert-Refused {Invoke-EccModTransaction @params -CanApply $ok -RestoreId $pending.Id} 'changed after'
    if([IO.File]::ReadAllText("$mods\first.jar") -ne 'personal'){throw 'External edit lost.'}
    [IO.File]::WriteAllText("$mods\first.jar",'one')
    & $engine -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $PSCommandPath -Mode Recover -Token $Token
    if($LASTEXITCODE){throw 'Fresh worker failed to restore.'}
    $installed=Invoke-EccModTransaction @params -CanApply $ok -Stage $one
    $current=@(Get-EccModHistory @params)[0]
    $meta=$current.Packages[0]
    if($current.Status -ne 'Installed' -or !$current.CanRestore -or $current.Id -ne $installed.Id -or $meta.ProjectId -ne '111' -or
       $meta.FileId -ne '1' -or $meta.Path -ne 'managed.jar' -or $meta.Name -ne 'Local fixture' -or
       $meta.Sha256 -ne (Get-EccModHash "$mods\managed.jar") -or ($meta.Required -join ',') -ne '212,213'){throw 'Managed identity was not retained.'}
    $other=$params.Clone()
    $other.GameRoot="$base\Games\Other"
    $null=[IO.Directory]::CreateDirectory($other.GameRoot)
    if(@(Get-EccModHistory @other).Count){throw 'History attached to another game folder.'}
    Assert-Refused {Invoke-EccModTransaction @other -CanApply $ok -RestoreId $installed.Id} 'selection'
    $store="$base\Requirements\GameWork\Mods\MC"
    $guard=[IO.File]::Open("$store\.lock",'Open','ReadWrite','None')
    try{Assert-Refused {Get-EccModHistory @params} 'busy'}finally{$guard.Dispose()}
    $ledger="$store\history.dat"
    $original=[IO.File]::ReadAllBytes($ledger)
    $bad=$original.Clone()
    $bad[-2]=$bad[-2] -bxor 1
    [IO.File]::WriteAllBytes($ledger,$bad)
    Assert-Refused {Get-EccModHistory @params} 'history verification'
    Assert-Refused {Invoke-EccModTransaction @params -CanApply $ok -RestoreId $installed.Id} 'history verification'
    [IO.File]::WriteAllBytes($ledger,$original)
    $receipt="$store\$($installed.Id)\receipt.json"
    $bytes=[IO.File]::ReadAllBytes($receipt)
    [IO.File]::AppendAllText($receipt,' ')
    Assert-Refused {Invoke-EccModTransaction @params -CanApply $ok -RestoreId $installed.Id -ReceiptHash (Get-EccModHash $receipt)} 'record changed'
    [IO.File]::WriteAllBytes($receipt,$bytes)
    $same=New-SourcePackage 'managed.jar' 'second' '111' '2'
    $upgrade=Invoke-EccModTransaction @params -CanApply $ok -Stage $same -Expected @{'managed.jar'=$meta.Sha256}
    $rename=New-SourcePackage 'renamed.jar' 'third' '111' '3'
    $remove=@{'managed.jar'=(Get-EccModHash "$mods\managed.jar")}
    $guard=[IO.File]::Open("$mods\managed.jar",'Open','Read','Read')
    try{
        Assert-Refused {Invoke-EccModTransaction @params -CanApply $ok -Stage $rename -RemoveExpected $remove} 'file access'
    }finally{$guard.Dispose()}
    if([IO.File]::Exists("$mods\renamed.jar") -or [IO.File]::ReadAllText("$mods\managed.jar") -ne 'second'){throw 'Locked replacement changed files.'}
    $protected="$mods\managed.jar"
    $attributes=[IO.File]::GetAttributes($protected)
    try{
        [IO.File]::SetAttributes($protected,($attributes -bor [IO.FileAttributes]::ReadOnly))
        Assert-Refused {Invoke-EccModTransaction @params -CanApply $ok -Stage $rename -RemoveExpected $remove} 'file access'
        if([IO.File]::Exists("$mods\renamed.jar") -or [IO.File]::ReadAllText($protected) -ne 'second'){throw 'Read-only file changed.'}
    }finally{if([IO.File]::Exists($protected)){[IO.File]::SetAttributes($protected,$attributes)}}
    $script:cancelAfterRemoval=$false
    Assert-Refused {
        Invoke-EccModTransaction @params -CanApply $ok -Stage $rename -RemoveExpected $remove -Progress {
            param($completed) $script:cancelAfterRemoval=$completed -eq 2
        } -Cancelled {$script:cancelAfterRemoval}
    } 'cancel'
    if([IO.File]::Exists("$mods\renamed.jar") -or [IO.File]::ReadAllText("$mods\managed.jar") -ne 'second'){throw 'Cancelled replacement lost its original.'}
    $changed=Invoke-EccModTransaction @params -CanApply $ok -Stage $rename -RemoveExpected $remove
    if([IO.File]::Exists("$mods\managed.jar") -or [IO.File]::ReadAllText("$mods\renamed.jar") -ne 'third'){throw 'Rename failed.'}
    [IO.File]::WriteAllText("$mods\managed.jar",'user data')
    Assert-Refused {Invoke-EccModTransaction @params -CanApply $ok -RestoreId $changed.Id} 'No previous server files'
    if(![IO.File]::Exists("$mods\renamed.jar") -or [IO.File]::ReadAllText("$mods\managed.jar") -ne 'user data'){throw 'Rename restore overwrite.'}
    [IO.File]::Delete("$mods\managed.jar")
    foreach($item in $changed,$upgrade){
        Assert-Refused {Invoke-EccModTransaction @params -CanApply $ok -RestoreId $item.Id} 'No previous server files'
        if([IO.Directory]::Exists("$store\$($item.Id)\files")){throw 'Automatic backup detected.'}
    }
    foreach($kind in 'MinecraftPack','HytalePack'){
        $packParams=$params.Clone()
        $packParams.Kind=$kind
        $pack=New-SourcePackage 'config/fixture.ini' 'pack defaults' '322'
        $target=Get-EccDetachedPack $base $game 322
        $parentFolder=[IO.Path]::GetDirectoryName($target)
        Assert-Refused {Invoke-EccModTransaction @packParams -CanApply $ok -PackId '../3' -Stage $pack} 'project'
        $script:cancelPack=$false
        Assert-Refused {
            Invoke-EccModTransaction @packParams -CanApply $ok -PackId 322 -Stage $pack -Progress {$script:cancelPack=$true} -Cancelled {$script:cancelPack}
        } 'cancel'
        if([IO.Directory]::Exists($target) -or [IO.Directory]::GetDirectories($parentFolder,'.ecc-stage-*').Count){throw 'Cancelled pack published or retained partial files.'}
        $change=Invoke-EccModTransaction @packParams -CanApply $ok -PackId 322 -Stage $pack -Progress {
            if([IO.Directory]::GetDirectories($parentFolder,'.ecc-stage-*').Count){throw 'Server-side staging detected.'}
        }
        if([IO.File]::ReadAllText("$target\config\fixture.ini") -ne 'pack defaults'){throw 'Pack file not published.'}
        Assert-Refused {Invoke-EccModTransaction @packParams -CanApply $ok -PackId 322 -Stage $pack} 'new project folder'
        [IO.File]::WriteAllText("$target\preserve.txt",'custom')
        Invoke-EccModTransaction @packParams -CanApply $ok -RestoreId $change.Id
        if([IO.File]::Exists("$target\config\fixture.ini") -or [IO.File]::ReadAllText("$target\preserve.txt") -ne 'custom'){throw 'Pack restore lost user data.'}
        [IO.File]::Delete("$target\preserve.txt")
        [IO.Directory]::Delete($target,$false)
    }
    $client=$params.Clone()
    $client.Kind='SptClient'
    $client.Prefix='SPT'
    $dll=New-SourcePackage 'BepInEx/plugins/demo.dll' 'dll'
    $dll.Files[0]|Add-Member NoteProperty TargetPath 'demo.dll'
    $standalone=Invoke-EccModTransaction @client -Stage $dll -CanApply $ok
    Invoke-EccModTransaction @client -CanApply $ok -RestoreId $standalone.Id
    $dll.Files[0].TargetPath='Demo\demo.dll'
    $folderInstall=Invoke-EccModTransaction @client -Stage $dll -CanApply $ok
    if(![IO.File]::Exists("$game\BepInEx\plugins\Demo\demo.dll")){throw 'Client plugin mapping failed.'}
    Invoke-EccModTransaction @client -CanApply $ok -RestoreId $folderInstall.Id
    foreach($level in 'CONTEXT','DEBUG','ERROR','PERF'){
        if(!($script:traceRows -match "^$level ")){throw "Missing $level event."}
    }
    if($script:traceRows -match 'user data|managed.jar|history9-|[A-Z]:\\'){throw 'Private information in trace.'}
    "PASS cold recovery, portable rebase, history integrity, updates and restores, exclusive profile lock, both pack kinds, SPT client and four trace categories. $script:blocked negative checks."
}finally{
    if([IO.Path]::GetDirectoryName($fixture) -eq $PSScriptRoot -and [IO.Path]::GetFileName($fixture) -match '^history9-[a-f0-9]{32}$' -and
       [IO.Directory]::Exists($fixture)){
        # File.Copy preserves ReadOnly on the disposable backup as well.
        Remove-Item -LiteralPath (LocalPath $fixture) -Recurse -Force -ErrorAction Stop
    }
}
