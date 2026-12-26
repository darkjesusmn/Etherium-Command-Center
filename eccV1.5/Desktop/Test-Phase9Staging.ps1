# Windows PowerShell 5.1. All packages and stage folders are disposable.
param([switch]$SkipLinkFixtures)
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1"
. "$PSScriptRoot\LocalGuards.ps1"
. "$PSScriptRoot\ModStaging.ps1"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$fixture=Join-Path $PSScriptRoot ('Host\obj\stage9-'+[guid]::NewGuid().ToString('N'))
$stagePath="$fixture\Requirements\Downloads\ModStaging\$([guid]::NewGuid().ToString('N'))"
$sample="$fixture\sample.jar"
$package="$fixture\sample.zip"
$argsFile=@{EccRoot=$fixture;StageRoot=$stagePath;Source=$sample;Kind='File'}
$argsZip=@{EccRoot=$fixture;StageRoot=$stagePath;Source=$package;Kind='Zip'}
$script:rejected=0
function New-FixtureZip([string[]]$Names,[int]$Attributes=0){
    [IO.File]::Delete($package)
    $zip=[IO.Compression.ZipFile]::Open($package,'Create')
    try{
        foreach($name in $Names){
            $entry=$zip.CreateEntry($name)
            if($Attributes){$entry.ExternalAttributes=$Attributes}
            if(!$name.EndsWith('/')){
                $writer=[IO.StreamWriter]::new($entry.Open())
                try{$writer.Write('fixture contents')}finally{$writer.Dispose()}
            }
        }
    }finally{$zip.Dispose()}
}
function Assert-StageRejected([scriptblock]$Action,[string]$Expected,[switch]$Keep){
    try{$null=& $Action}
    catch{
        if($_.Exception.Message -notmatch $Expected){throw}
        if(!$Keep -and [IO.Directory]::Exists($stagePath)){throw 'A partial staging folder survived failure.'}
        $script:rejected++
        return
    }
    throw "Expected staging failure matching $Expected."
}
function Set-FixtureCentral([int]$Offset,[byte]$Value){
    $data=[IO.File]::ReadAllBytes($package)
    $start=[BitConverter]::ToInt32($data,$data.Length-6)
    $data[$start+$Offset]=$data[$start+$Offset] -bxor $Value
    [IO.File]::WriteAllBytes($package,$data)
}
[void][IO.Directory]::CreateDirectory($fixture)
try{
    $data=[byte[]]::new(512KB)
    [Random]::new(9).NextBytes($data)
    [IO.File]::WriteAllBytes($sample,$data)
    $expected=(Get-FileHash -LiteralPath $sample).Hash
    $script:progressBytes=-1
    $report={param($done,$length)
        if($done -le $script:progressBytes -or $done -gt $length -or $length -ne 512KB){throw 'Invalid progress.'}
        $script:progressBytes=$done
    }
    $result=Invoke-EccModStage @argsFile -RelativePath 'mods/test.jar' -ExpectedBytes 512KB -Sha256 $expected.ToLowerInvariant() -Progress $report
    if($result.StageRoot -cne $stagePath -or $result.Files.Count -ne 1 -or $result.Files[0].IsConfig -or
       $result.Files[0].RelativePath -cne 'mods\test.jar' -or $result.Files[0].Bytes -ne 512KB -or $result.Files[0].Sha256 -ne $expected -or
       (Get-FileHash -LiteralPath "$stagePath\mods\test.jar").Hash -ne $expected -or $script:progressBytes -ne 512KB){throw 'File staging mismatch.'}
    Assert-StageRejected {Invoke-EccModStage @argsFile} 'reserve' -Keep
    if((Get-FileHash -LiteralPath "$stagePath\mods\test.jar").Hash -ne $expected){throw 'Existing file replaced.'}
    Remove-EccModStage $fixture $stagePath
    Assert-StageRejected {Remove-EccModStage $fixture "$fixture\Requirements\Downloads"} 'Invalid ECC'
    Assert-StageRejected {Invoke-EccModStage -EccRoot $fixture -StageRoot "$fixture\other\$([guid]::NewGuid().ToString('N'))" -Source $sample} 'Invalid ECC'
    Assert-StageRejected {Invoke-EccModStage @argsFile -AvailableBytes 32} 'Insufficient'
    Assert-StageRejected {Invoke-EccModStage @argsFile -ExpectedBytes 4} 'size mismatch'
    Assert-StageRejected {Invoke-EccModStage @argsFile -Sha256 ('0'*64)} 'checksum mismatch'
    Assert-StageRejected {Invoke-EccModStage @argsFile -Sha256 'invalid'} 'Invalid mod SHA'
    Assert-StageRejected {Invoke-EccModStage @argsFile -RelativePath '..\redirect.jar'} 'unsafe'
    $script:progressBytes=-1
    Assert-StageRejected {Invoke-EccModStage @argsFile -Progress $report -Cancelled {$script:progressBytes -gt 0}} 'cancelled'
    if($script:progressBytes -le 0 -or $script:progressBytes -ge 512KB){throw 'Cancellation did not interrupt a partial copy.'}
    Assert-StageRejected {Invoke-EccModStage @argsFile -Progress {param($done) if($done){throw [UnauthorizedAccessException]::new('FIXTURE_SECRET')}}} 'Permission denied'
    if($SkipLinkFixtures){'SKIP real NTFS hard link and junction fixtures.'}else{
        $hard="$fixture\hard.jar"
        $null=New-Item -ItemType HardLink -Path $hard -Target $sample
        try{Assert-StageRejected {Invoke-EccModStage @argsFile} 'regular mod file'}finally{[IO.File]::Delete($hard)}
        $link="$fixture\junction"
        $null=[IO.Directory]::CreateDirectory("$fixture\linked")
        [IO.File]::Copy($sample,"$fixture\linked\sample.jar")
        $null=New-Item -ItemType Junction -Path $link -Target "$fixture\linked"
        try{Assert-StageRejected {Invoke-EccModStage -EccRoot $fixture -StageRoot $stagePath -Source "$link\sample.jar"} 'links or junctions'}
        finally{[IO.Directory]::Delete($link,$false)}
        $null=[IO.Directory]::CreateDirectory($stagePath)
        $null=New-Item -ItemType Junction -Path "$stagePath\replacement" -Target "$fixture\linked"
        try{
            Assert-StageRejected {Remove-EccModStage $fixture $stagePath} 'linked item' -Keep
            if((Get-FileHash -LiteralPath "$fixture\linked\sample.jar").Hash -ne $expected){throw 'Cleanup changed a linked target.'}
        }finally{
            [IO.Directory]::Delete("$stagePath\replacement",$false)
            Remove-EccModStage $fixture $stagePath
        }
    }
    New-FixtureZip @('pack/','pack/package.json','pack/core.dll','pack/settings.ini','pack/config/custom.txt','pack/data.json')
    $zipHash=(Get-FileHash -LiteralPath $package).Hash
    $zipBytes=[IO.FileInfo]::new($package).Length
    $result=Invoke-EccModStage @argsZip -Sha256 $zipHash -ExpectedBytes $zipBytes
    if($result.Files.Count -ne 5 -or $result.Sha256 -ne $zipHash -or $result.Bytes -ne $zipBytes -or
       $result.ExpandedBytes -ne 80 -or @($result.Files | Where-Object IsConfig).Count -ne 3){throw 'ZIP manifest mismatch.'}
    foreach($f in $result.Files){
        if($f.Sha256 -ne (Get-FileHash -LiteralPath "$stagePath\$($f.RelativePath)").Hash -or $f.Bytes -ne 16){throw 'ZIP content mismatch.'}
    }
    Remove-EccModStage $fixture $stagePath
    Assert-StageRejected {Invoke-EccModStage @argsZip -Sha256 ('1'*64)} 'checksum mismatch'
    $script:seen=0
    Assert-StageRejected {Invoke-EccModStage @argsZip -Progress {param($done) $script:seen=$done} -Cancelled {$script:seen -gt 0}} 'cancelled'
    foreach($unsafe in '../outside','dir\..\outside','//remote/item','/root','file:ads','NUL.txt','con .ini','bad.','bad ','x.lnk','a//b','short~1.dat'){
        New-FixtureZip @('normal.dll',$unsafe)
        Assert-StageRejected {Invoke-EccModStage @argsZip} 'unsafe'
    }
    foreach($attrs in 1024,0xa0000000,0x10000000,0x40000000){
        New-FixtureZip @('linked') $attrs
        Assert-StageRejected {Invoke-EccModStage @argsZip} 'Unsupported link'
    }
    foreach($collision in @(@('Pack/Core','pack\CORE'),@('folder','folder/test'),@('dir/test','DIR'),@('dir/','DIR/'))){
        New-FixtureZip $collision
        Assert-StageRejected {Invoke-EccModStage @argsZip} 'conflict'
    }
    New-FixtureZip @('test')
    Set-FixtureCentral 16 1
    Assert-StageRejected {Invoke-EccModStage @argsZip} 'corrupt'
    New-FixtureZip @('test')
    Set-FixtureCentral 8 1
    Assert-StageRejected {Invoke-EccModStage @argsZip} 'unsupported mod ZIP'
    New-FixtureZip @('test')
    $data=[IO.File]::ReadAllBytes($package)
    foreach($endOffset in 14,12){[BitConverter]::GetBytes([uint16]10001).CopyTo($data,$data.Length-$endOffset)}
    [IO.File]::WriteAllBytes($package,$data)
    Assert-StageRejected {Invoke-EccModStage @argsZip} 'unsupported mod ZIP'
    New-FixtureZip @('test')
    Set-FixtureCentral 27 64
    Assert-StageRejected {Invoke-EccModStage @argsZip} 'Expanded mod exceeds'
    New-FixtureZip @('test')
    Set-FixtureCentral 24 8
    Assert-StageRejected {Invoke-EccModStage @argsZip} 'corrupt'
    New-FixtureZip @('test')
    Set-FixtureCentral 24 17
    # Newer .NET builds may reject the size mismatch inside ZipArchive.Read.
    Assert-StageRejected {Invoke-EccModStage @argsZip} 'exceeds its declared size|corrupt mod ZIP'
    [IO.File]::WriteAllText($package,'not a zip')
    Assert-StageRejected {Invoke-EccModStage @argsZip} 'unsupported mod ZIP'
    if((Get-FileHash -LiteralPath $sample).Hash -ne $expected){throw 'Source modified.'}
    $timing=$script:eccWork['Invoke-EccModStage']
    $removeChecks=if($SkipLinkFixtures){1}else{2}
    if($timing.errors -ne ($script:rejected-$removeChecks) -or $timing.calls -ne ($timing.errors+2) -or $timing.ms -le 0){throw 'Worker timings incomplete.'}
    if(($script:eccWork|ConvertTo-Json) -match 'FIXTURE_SECRET|sample\.jar|stage9-'){throw 'Private data in worker timing.'}
    "PASS Phase 9 staging: 2 successful manifests, $script:rejected negative checks, $($timing.calls) timed stage attempts. Disposable local files only."
}finally{
    if($fixture.StartsWith("$PSScriptRoot\Host\obj\stage9-",[StringComparison]::OrdinalIgnoreCase) -and
       [IO.Directory]::Exists($fixture)){[IO.Directory]::Delete($fixture,$true)}
}
