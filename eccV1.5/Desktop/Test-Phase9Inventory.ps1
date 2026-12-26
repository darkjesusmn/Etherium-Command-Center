# Invoke the actual Windows PowerShell game worker with a disposable data root.
param([switch]$SkipLinkFixtures)
$ErrorActionPreference='Stop'
$fixture=Join-Path $PSScriptRoot ('Host\obj\inventory9-'+[guid]::NewGuid().ToString('N'))
$game="$fixture\Game"
$mods="$game\mods"
$profile="$fixture\Profiles\TEST.json"
. "$PSScriptRoot\Test-Phase9Worker.ps1"
$utf8=[Text.UTF8Encoding]::new($false)
function Invoke-InventoryFixture([string]$Revision=$savedHash){
    $request=@{prefix='TEST';operation='Inspect';profileRevision=$Revision}
    $reply=Invoke-GameFixtureWorker $request $fixture
    return $reply | ConvertFrom-Json
}
try{
    $null=[IO.Directory]::CreateDirectory("$fixture\Profiles")
    $null=[IO.Directory]::CreateDirectory($game)
    $definition=@{Prefix='TEST';KnownGame='Minecraft';GameName='Minecraft';FolderPath=$game;ProcessName='java';ExePath='java.exe'}
    [IO.File]::WriteAllText($profile,($definition|ConvertTo-Json),$utf8)
    $savedHash=(Get-FileHash -LiteralPath $profile).Hash
    $empty=Invoke-InventoryFixture
    if(!$empty.ok -or $empty.result.game -ne 'Minecraft' -or $empty.result.files.Count -or
       $null -eq $empty.result.minecraft.mods -or $empty.result.minecraft.mods.Count -or [IO.Directory]::Exists($mods)){
        throw "Missing-folder inventory failed. $($empty.error)"
    }
    if((Invoke-InventoryFixture ('F'*64)).ok){throw 'Stale profile accepted.'}
    $null=[IO.Directory]::CreateDirectory("$fixture\outside")
    [IO.File]::WriteAllText("$fixture\outside\foreign.jar",'DO_NOT_READ',$utf8)
    if($SkipLinkFixtures){'SKIP NTFS junction and hard-link checks.'}else{
        $null=New-Item -ItemType Junction -Path $mods -Target "$fixture\outside"
        try{
            $linked=Invoke-InventoryFixture
            if($linked.ok -or $linked.error -notmatch 'links or junctions' -or $linked.work.MinecraftInventory.errors -ne 1){
                throw 'A linked mods folder was not rejected and timed.'
            }
        }finally{[IO.Directory]::Delete($mods,$false)}
    }
    $null=[IO.Directory]::CreateDirectory("$mods\subfolder")
    foreach($file in 'example-123.JAR','manual.jar.disabled','subfolder\ignored.jar','config.json','note.jar.bak','example.dll'){
        [IO.File]::WriteAllText("$mods\$file",'1234567',$utf8)
    }
    if(!$SkipLinkFixtures){$null=New-Item -ItemType HardLink -Path "$mods\alias.jar" -Target "$fixture\outside\foreign.jar"}
    $reply=Invoke-InventoryFixture
    if(!$reply.ok -or $reply.result.files.Count -ne 2 -or $reply.result.minecraft.mods.Count -ne 2){
        throw "Unexpected inventory. $($reply.error) $($reply.result.files.name)"
    }
    foreach($row in $reply.result.files){
        if($row.kind -cne 'mod' -or $row.folder -cne $mods -or $row.origin -cne 'manual' -or $row.size -ne 7 -or
           $row.name -cnotin 'example-123.JAR','manual.jar.disabled' -or $row.enabled -isnot [bool] -or
           $row.enabled -ne ($row.name -ceq 'example-123.JAR') -or $row.projectId -or $row.provider -or $row.fileId){
            throw 'Unverified identity, incorrect file descriptor or state.'
        }
    }
    if($reply.work.MinecraftInventory.calls -ne 1 -or $reply.work.MinecraftInventory.errors -ne 0 -or
       ($reply.work|ConvertTo-Json) -match 'example-123|inventory9-|DO_NOT_READ'){throw 'Inventory timing missing or unsafe.'}
    if((Get-FileHash -LiteralPath $profile).Hash -ne $savedHash -or
       [IO.File]::ReadAllText("$mods\manual.jar.disabled") -cne '1234567' -or
       [IO.File]::ReadAllText("$fixture\outside\foreign.jar") -cne 'DO_NOT_READ'){throw 'Fixture contents changed.'}
    'PASS Minecraft Inspect worker. Missing folder, stale revision, top-level active and disabled JARs, manual origin, timing and read-only checks.'
}finally{
    if($fixture.StartsWith("$PSScriptRoot\Host\obj\inventory9-",[StringComparison]::OrdinalIgnoreCase) -and
       [IO.Directory]::Exists($fixture)){[IO.Directory]::Delete($fixture,$true)}
}
