# No actual profiles, game processes or downloaded code are run by this fixture.
[CmdletBinding()]
param([switch]$PublicForge,[switch]$PublicUpgrade)
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1"
. "$PSScriptRoot\LocalGuards.ps1"
. "$PSScriptRoot\ModStaging.ps1"
. "$PSScriptRoot\ModTransaction.ps1"
. "$PSScriptRoot\SptMods.ps1"
function Local($path){LocalPath $path}
$fixture=Join-Path $PSScriptRoot ('ecc-phase10-spt-'+[guid]::NewGuid().ToString('N'))
$stageRoot="$fixture\Requirements\GameWork\ModStaging\$([guid]::NewGuid().ToString('N'))"
$forgeCache="$fixture\Requirements\GameWork\SPT\FIXTURE"
$archive="$forgeCache\$([guid]::NewGuid().ToString('N')).zip"
function Test-SptForgeOffline{
    $entry=@{id=14581;version='1.1.5';spt_version_constraint='~4.1';fika_compatibility='unknown'
      link='https://sp-mod.com/mod/download/1343/skipper/1.1.5';builds=@(@{verification_status='passed'})
      content_length=123;description='<p>Release notes.</p>'}
    $sample=@{id=1343;name='Fixture';slug='sample';teaser='';description='<p>Details &amp; instructions</p>'
      thumbnail='https://files.sp-mod.com/mods/123.png?secret=no';versions=@($entry)}
    function Read-SptForgeUrl([uri]$uri,[string]$path,[long]$expected=0){
        if($path){
            if($mode -eq '7z'){[IO.File]::WriteAllBytes($path,[byte[]](55,122,188,175,39,28));return}
            $zip=[IO.Compression.ZipFile]::Open($path,'Create')
            try{
                $writer=[IO.StreamWriter]::new($zip.CreateEntry('BepInEx/plugins/Terkoiz.Skipper/terkoiz-skipper.dll').Open())
                try{$writer.Write('inert offline fixture')}finally{$writer.Dispose()}
            }finally{$zip.Dispose()}
            return
        }
        if($uri.AbsolutePath -eq '/api/v0/mods'){
            if($uri.Query -notlike '*sort=-downloads*'){throw 'Wrong landing sort.'}
            return @{success=$true;data=@($sample)}
        }
        if($uri.AbsolutePath -eq '/api/v0/mod/1343/versions'){
            if($mode -eq 'offline'){throw 'Unavailable'}
            return @{success=$true;data=@(@{id=14581;dependencies=@(@{id=902;name='BigBrain'})})}
        }
        @{success=$true;data=$sample}
    }
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $row=(Invoke-SptForge @{op='Search'}).items[0]
    if($row.summary -ne 'Details & instructions' -or $row.thumbnail){throw 'Unsafe thumbnail or missing fallback.'}
    $mode='offline'
    if($null -ne (Invoke-SptForge @{op='Versions';modId=1343}).versions[0].required){throw 'Missing dependency lookup must remain unknown.'}
    $request=@{modId=1343;versionId=14581}
    $mode='7z'
    try{$null=Save-SptForgeArchive $request $archive;throw '7z unexpectedly accepted.'}
    catch [IO.InvalidDataException]{if($_.Exception.Message -notlike '*ZIP*'){throw}}
    if([IO.File]::Exists($archive)){throw 'Unsupported download retained.'}
    $mode='zip'
    $entry.sha256='0'*64
    try{$null=Save-SptForgeArchive $request $archive;throw 'Invalid SHA accepted.'}
    catch{if($_.Exception.Message -ne 'Forge SHA-256 mismatch.'){throw}}
    if([IO.File]::Exists($archive)){throw 'Corrupt download retained.'}
    $entry.sha256=''
    $receipt=Save-SptForgeArchive $request $archive
    if($receipt.required.Count -ne 1 -or $receipt.required[0] -ne 902){throw 'Dependency ID lost.'}
    return $receipt
}
function New-SptClientFixture($game){
    $runtime="$game\SPT_Runtime"
    $plugins="$game\BepInEx\plugins"
    foreach($path in $runtime,"$plugins\spt","$game\BepInEx\config"){[void][IO.Directory]::CreateDirectory($path)}
    # A version resource for FileVersionInfo only. Never start a server or load a plugin.
    Add-Type -TypeDefinition '[assembly:System.Reflection.AssemblyVersion("4.1.6.0")] [assembly:System.Reflection.AssemblyFileVersion("4.1.6.0")] [assembly:System.Reflection.AssemblyInformationalVersion("4.1.6")] public class SptVersionResource {}' -OutputAssembly "$runtime\SPT.Server.dll"
    [IO.File]::WriteAllText("$runtime\SPT.Server.exe",'')
    [IO.File]::WriteAllText("$game\EscapeFromTarkov.exe",'')
    [IO.File]::WriteAllText("$plugins\spt\spt-core.dll",'marker')
    [IO.File]::WriteAllText("$plugins\Unrelated.dll",'unrelated')
    [IO.File]::WriteAllText("$game\BepInEx\config\example.cfg",'settings')
}
function Test-SptClientLifecycle($metadata){
    $game="$fixture\Games\SPT"
    New-SptClientFixture $game
    $plugins="$game\BepInEx\plugins"
    $target="$plugins\Terkoiz.Skipper\terkoiz-skipper.dll"
    $profile=@{FolderPath=$game}
    $policy=@{EccRoot=$fixture;Prefix='SPT';Revision='D'*64;Digest=$metadata.hash;CanApply={$true}
        SptConstraint=$metadata.spt;Name=$metadata.name;Fika=$metadata.fika;Required=$metadata.required}
    $request=@{op='PreviewInstall';modId=1343;versionId=14581}
    $review=Invoke-SptMods $request $profile $fixture $policy
    if($review.serverVersion -ne '4.1.6' -or $review.preview.layout -ne 'Client' -or $review.preview.clientTarget -ne "$plugins\Terkoiz.Skipper"){throw 'Incorrect version or target.'}
    if(Get-SptVersionWarning $review.serverVersion $metadata.spt){throw 'Release constraint unresolved.'}
    try{$null=Get-SptVersionWarning '4.2.0' $metadata.spt;throw 'Wrong version accepted.'}catch [IO.InvalidDataException]{}
    "Preview: synthetic SPT $($review.serverVersion), requirement $($metadata.spt), client folder verified, 4.2.0 rejected."
    $request.op='Install'
    $request.previewToken=$review.preview.token
    $request.confirmClient=$true
    $policy.Cancelled={$true}
    try{$null=Invoke-SptMods $request $profile $fixture $policy;throw 'Pre-cancelled installation succeeded.'}catch [OperationCanceledException]{}
    if([IO.File]::Exists($target)){throw 'Cancellation published files.'}
    $policy.Cancelled=$null
    $null=Invoke-SptMods $request $profile $fixture $policy
    $inventory=Invoke-SptMods @{op='List'} $profile $fixture $policy
    $selected=@($inventory.installed|Where-Object folder -eq 'Terkoiz.Skipper')
    if($selected.Count -ne 1 -or !$selected[0].enabled -or $selected[0].scope -ne 'Client' -or ![IO.File]::Exists($target)){throw 'Installed client inventory mismatch.'}
    $history=@(Get-EccModHistory -EccRoot $fixture -GameRoot $game -Prefix SPT -Revision $policy.Revision -Kind SptClient)
    if($history.Count -ne 1 -or !$history[0].CanRestore -or $history[0].Packages[0].ProjectId -ne '1343'){throw 'Missing trusted receipt.'}
    if(!$selected[0].receiptVerified -or $selected[0].projectId -cne '1343' -or $selected[0].source){throw 'Unlinked installed client receipt.'}
    if(!$PublicForge){
        $original=[IO.File]::ReadAllBytes($target)
        try{
            [IO.File]::WriteAllBytes($target,[byte[]]::new($original.Length))
            $changed=(Invoke-SptMods @{op='List'} $profile $fixture $policy).installed|Where-Object folder -eq 'Terkoiz.Skipper'
            if(!$changed -or $changed.receiptVerified -or $changed.projectId){throw 'Changed DLL inherited a receipt.'}
        }finally{[IO.File]::WriteAllBytes($target,$original)}
        $receiptPath="$(Get-EccModStore $fixture SPT $policy.Revision)\$($history[0].Id)\receipt.json"
        $original=[IO.File]::ReadAllBytes($receiptPath)
        try{
            [IO.File]::AppendAllText($receiptPath,' ')
            $changed=(Invoke-SptMods @{op='List'} $profile $fixture $policy).installed|Where-Object folder -eq 'Terkoiz.Skipper'
            if(!$changed -or $changed.receiptVerified -or $changed.projectId){throw 'Changed receipt trusted.'}
        }finally{[IO.File]::WriteAllBytes($receiptPath,$original)}
    }
    'Install: cancellation before write, synthetic client publication, re-opened ECC inventory and receipt passed.'
    # Local inventory only. Synthetic version resources are never loaded as plugins.
    $mods="$game\SPT_Runtime\user\mods"
    foreach($dir in "$mods\Solarint-SAIN-ServerMod","$mods\fika-server","$plugins\SAIN","$plugins\DrakiaXYZ-Waypoints","$plugins\Fika","$plugins\Shared"){
        [void][IO.Directory]::CreateDirectory($dir)
    }
    foreach($dll in "$mods\Solarint-SAIN-ServerMod\SAIN-ServerMod.dll","$mods\fika-server\Fika.Server.dll",
            "$plugins\SAIN\SAIN.dll","$plugins\DrakiaXYZ-Waypoints\DrakiaXYZ-Waypoints.dll",
            "$plugins\DrakiaXYZ-BigBrain.dll","$plugins\Fika\Fika.Core.dll","$plugins\Shared\First.dll"){
        [IO.File]::Copy("$game\SPT_Runtime\SPT.Server.dll",$dll)
    }
    [IO.File]::WriteAllText("$plugins\Shared\Second.dll",'not a plugin')
    [IO.File]::WriteAllText("$plugins\Shared\package.json",'{"homepage":"https://sp-mod.com.evil.invalid/mod/123/example"}')
    [IO.File]::WriteAllText("$mods\Solarint-SAIN-ServerMod\package.json",'{"version":"5.2.1","author":"Solarint","homepage":"https://sp-mod.com/mod/791/sain"}')
    $manual=(Invoke-SptMods @{op='List'} $profile $fixture $policy).installed
    $sain=$manual|Where-Object folder -eq Solarint-SAIN-ServerMod
    if($sain.version -ne '5.2.1' -or $sain.projectId -ne '791' -or $sain.author -ne 'Solarint' -or $sain.components[0].version -notin '4.1.6','4.1.6.0'){throw 'Package and binary versions not distinguished.'}
    $shared=$manual|Where-Object folder -eq Shared
    if($shared.components.Count -ne 2 -or $shared.version -or $shared.canToggle -or $shared.source){throw 'Ambiguous component identity or unsafe source.'}
    foreach($query in 'SAIN','Waypoints','BigBrain'){
        $found=@($manual|Where-Object {$_.scope -eq 'Client' -and $_.searchName -eq $query})
        if($found.Count -ne 1 -or $found[0].version -notin '4.1.6','4.1.6.0' -or $found[0].projectId){throw "Invalid $query identity."}
    }
    if(@($manual|Where-Object {$_.protected -and !$_.canToggle}).Count -lt 3){throw 'Missing SPT and Fika protection.'}
    'PASS manual server and client DLLs, separate versions, Forge source filtering, protected and shared components.'
    if(!$PublicForge){
        $bundle=[IO.Directory]::CreateDirectory("$mods\ManualBundle")
        [IO.File]::Copy("$game\SPT_Runtime\SPT.Server.dll","$($bundle.FullName)\Example.dll")
        $manifest="$($bundle.FullName)\package.json"
        [IO.File]::WriteAllText($manifest,'{"name":"Example Mod","version":"unknown","homepage":"https://sp-mod.com/mod/791/sain","repository":"https://sp-mod.com/mod/902/bigbrain"}')
        $unit=Get-SptUnitMetadata $bundle
        if($unit.source -or $unit.projectId -or $unit.version -or !$unit.components[0].version -or $unit.searchName -ne 'Example Mod' -or $unit.review -notlike '*Conflicting*'){throw 'Ambiguous package was linked or compared.'}
        [IO.File]::WriteAllText($manifest,'[{"version":"1.0","url":"https://sp-mod.com/mod/791/sain"}]')
        $unit=Get-SptUnitMetadata $bundle
        if($unit.projectId -or $unit.version -or !$unit.review){throw 'Non-object package metadata was trusted.'}
        [IO.File]::WriteAllText($manifest,'{"version":"2.1.0","repository":"https://sp-mod.com/mod/902/bigbrain"}')
        $unit=Get-SptUnitMetadata $bundle
        if($unit.projectId -ne '902' -or $unit.version -ne '2.1.0'){throw 'Explicit project link or version missing.'}
        foreach($i in 1..32){[IO.File]::WriteAllText("$($bundle.FullName)\$i.dll",'fixture')}
        $unit=Get-SptUnitMetadata $bundle
        if(!$unit.partial -or $unit.projectId){throw 'Partial bundle linked.'}
        try{$null=Invoke-SptMods @{op='Disable';scope='Server';folder='ManualBundle'} $profile $fixture $policy;throw 'Partial toggle allowed.'}
        catch [IO.InvalidDataException]{if($_.Exception.Message -notlike '*Incomplete inspection*'){throw}}
        [IO.File]::WriteAllText("$($bundle.FullName)\FikaHeadlessManager.exe",'fixture')
        try{$null=Invoke-SptMods @{op='Disable';scope='Server';folder='ManualBundle'} $profile $fixture $policy;throw 'Protected toggle allowed.'}
        catch [IO.InvalidDataException]{if($_.Exception.Message -notlike '*protected*'){throw}}
        'PASS manual package identity, invalid versions, conflicting links, bounded bundle and nested Fika protection.'
    }
    $null=Invoke-EccModTransaction -EccRoot $fixture -GameRoot $game -Prefix SPT -Revision $policy.Revision -Kind SptClient -CanApply $policy.CanApply -RestoreId $history[0].Id
    $reloaded=Invoke-SptMods @{op='List'} $profile $fixture $policy
    if([IO.Directory]::Exists("$plugins\Terkoiz.Skipper") -or 'Terkoiz.Skipper' -in $reloaded.installed.folder -or
       [IO.File]::ReadAllText("$plugins\Unrelated.dll") -ne 'unrelated' -or
       [IO.File]::ReadAllText("$game\BepInEx\config\example.cfg") -ne 'settings'){throw 'Rollback or preservation failed.'}
    'Restore: verified removal and preserved unrelated DLL and settings. No loader execution.'
    if(!$PublicForge){
        [IO.File]::WriteAllText("$game\FikaHeadlessManager.exe",'fixture')
        $request.op='PreviewInstall'
        $policy.Fika='incompatible'
        try{$null=Invoke-SptMods $request $profile $fixture $policy;throw 'Incompatible headless release accepted.'}
        catch [IO.InvalidDataException]{if($_.Exception.Message -notlike '*incompatible with Fika*'){throw}}
        $policy.Fika='unknown'
        $warning=(Invoke-SptMods $request $profile $fixture $policy).preview.versionWarning
        if($warning -notlike '*Fika compatibility unconfirmed*902*'){throw 'Missing headless or dependency warning.'}
        'Headless: known incompatibility blocked and unknown Fika status warned with dependency ID.'
    }
}
function Test-SptMixedDependencies {
    . "$PSScriptRoot\ModProvider.ps1"
    $game="$fixture\Games\Mixed"
    New-SptClientFixture $game
    $profile=@{FolderPath=$game}
    $policy=@{EccRoot=$fixture;Prefix='Mixed';Revision='C'*64;CanApply={$true};SptConstraint='4.1.x';Fika='compatible'}
    $plugins="$game\BepInEx\plugins"
    $mods="$game\SPT_Runtime\user\mods"
    [void][IO.Directory]::CreateDirectory("$mods\Manual")
    [IO.File]::WriteAllText("$mods\Manual\config.json",'saved')
    # Synthetic content and IDs. Resolve a version-specific dependency list
    # through the same adapter while preventing any external request.
    function Read-SptForgeUrl([uri]$uri){
        if($uri.AbsolutePath -ne '/api/v0/mod/9003/versions'){throw 'Unexpected fixture request.'}
        @{success=$true;data=@(
            @{id=100;dependencies=@(@{id=9999;name='Wrong release'})}
            @{id=101;dependencies=@(@{id=9001;name='Fixture library'},@{id=9002;name='Fixture assets'})}
        )}
    }
    $required=(Get-SptForgeRequirements 9003)['101']
    if(($required.id -join ',') -ne '9001,9002'){throw 'Wrong release dependencies.'}
    foreach($kind in 'SptClient','SptServer'){
        foreach($unsupported in 'Library\data\assets.bin','Assets\assets\example.txt'){
            try{Assert-EccModFile $kind $unsupported;throw "Unexpectedly accepted $kind $unsupported"}
            catch [IO.InvalidDataException]{if($_.Exception.Message -notlike '*outside supported plugin code and assets*'){throw}}
        }
    }
    'PASS both SPT plugin policies refused .bin and .txt assets.'
    $packages=@(
        @{id=9001;layout='Mixed';files=@('SPT_Runtime/user/mods/Library/Lib.dll','BepInEx/plugins/Library/Lib.Client.dll','BepInEx/plugins/Library/data/assets.bundle')}
        @{id=9002;layout='Server';files=@('user/mods/Assets/Assets.dll','user/mods/Assets/assets/example.png')}
        @{id=9003;layout='Server';files=@('SPT/user/mods/Consumer/Consumer.dll');required=$required.id}
    )
    foreach($package in $packages){
        $zipPath="$fixture\$($package.id)-101.zip"
        $zip=[IO.Compression.ZipFile]::Open($zipPath,'Create')
        try{
            foreach($file in $package.files){
                $writer=[IO.StreamWriter]::new($zip.CreateEntry($file).Open())
                try{$writer.Write('fixture '+$file)}finally{$writer.Dispose()}
            }
        }finally{$zip.Dispose()}
        $policy.Digest=Get-EccModHash $zipPath
        $policy.Required=$package.required
        $request=@{op='PreviewInstall';modId=$package.id;versionId=101}
        $preview=(Invoke-SptMods $request $profile $fixture $policy).preview
        if($preview.layout -ne $package.layout -or !$preview.serverTarget.StartsWith("$mods\")){throw 'Invalid server preview.'}
        if($package.required -and $preview.versionWarning -notlike '*9001, 9002*'){throw 'Dependency warning missing.'}
        $request.op='Install'
        $request.previewToken=$preview.token
        $request.confirmClient=$true
        if($package.layout -eq 'Mixed'){
            if($preview.clientTarget -ne "$plugins\Library" -or $preview.clientFiles -ne 2){throw 'Invalid client preview.'}
            $policy.Cancelled={ [IO.File]::Exists("$mods\Library\Lib.dll") }
            try{$null=Invoke-SptMods $request $profile $fixture $policy;throw 'Expected interruption.'}
            catch [OperationCanceledException]{}
            if([IO.Directory]::Exists("$mods\Library") -or [IO.Directory]::Exists("$plugins\Library")){throw 'Partial mixed install.'}
            $policy.Cancelled=$null
        }
        $null=Invoke-SptMods $request $profile $fixture $policy
    }
    $inventory=Invoke-SptMods @{op='List'} $profile $fixture $policy
    $active=@($inventory.installed|Where-Object {$_.enabled -and $_.folder -in 'Library','Assets','Consumer'})
    if($active.Count -ne 4 -or @($active|Where-Object scope -eq 'Server').Count -ne 3){throw 'Mixed inventory incomplete.'}
    foreach($unit in $active){
        $expected=@{Library='9001';Assets='9002';Consumer='9003'}[$unit.folder]
        if(!$unit.receiptVerified -or $unit.projectId -cne $expected){throw "Incorrect $($unit.scope) receipt for $($unit.folder)."}
    }
    [IO.File]::WriteAllText("$mods\Consumer\package.json",'{"url":"https://sp-mod.com/mod/791/sain"}')
    try{
        $conflict=(Invoke-SptMods @{op='List'} $profile $fixture $policy).installed|Where-Object folder -eq Consumer
        if(!$conflict.review -or $conflict.source -or $conflict.projectId -or $conflict.receiptVerified){throw 'Conflicting project trusted.'}
    }finally{[IO.File]::Delete("$mods\Consumer\package.json")}
    'PASS receipt links for server and client, modified DLL, altered receipt and conflicting package.'
    if([IO.File]::ReadAllText("$plugins\Library\data\assets.bundle") -ne 'fixture BepInEx/plugins/Library/data/assets.bundle'){throw 'Client assets changed.'}
    $history=(Invoke-ModHistoryAction @{op='History'} $policy SPT $game $profile).history
    $installed=@($history|Where-Object Status -eq 'Installed')
    $consumer=$installed|Where-Object {$_.Packages[0].ProjectId -eq '9003'}
    if($installed.Count -ne 4 -or !$consumer.CanRestore -or ($consumer.Packages[0].Required -join ',') -ne '9001,9002'){throw 'Dependency receipt mismatch.'}
    foreach($scope in 'Server','Client'){
        try{$null=Invoke-SptMods @{op='Disable';scope=$scope;folder='Library'} $profile $fixture $policy;throw 'Disabled a required mod.'}
        catch [IO.InvalidDataException]{if($_.Exception.Message -notlike '*requires this project*'){throw}}
    }
    foreach($entry in $installed){
        if($entry.Id -eq $consumer.Id){continue}
        if($entry.CanRestore){throw 'Dependency exposed for restore.'}
        try{$null=Invoke-ModHistoryAction @{op='Restore';transactionId=$entry.Id} $policy SPT $game $profile;throw 'Dependency restore unexpected.'}
        catch [IO.InvalidDataException]{if($_.Exception.Message -notlike '*dependent*'){throw}}
    }
    $null=Invoke-ModHistoryAction @{op='Restore';transactionId=$consumer.Id} $policy SPT $game $profile
    foreach($op in 'Disable','Enable'){
        $null=Invoke-SptMods @{op=$op;scope='Server';folder='Library'} $profile $fixture $policy
    }
    foreach($entry in $installed){
        if($entry.Id -ne $consumer.Id){$null=Invoke-ModHistoryAction @{op='Restore';transactionId=$entry.Id} $policy SPT $game $profile}
    }
    foreach($path in "$mods\Consumer","$mods\Library","$mods\Assets","$plugins\Library"){
        if([IO.Directory]::Exists($path)){throw 'Installed folder remained after recovery.'}
    }
    if([IO.File]::ReadAllText("$mods\Manual\config.json") -ne 'saved' -or
       [IO.File]::ReadAllText("$plugins\Unrelated.dll") -ne 'unrelated' -or
       [IO.File]::ReadAllText("$game\BepInEx\config\example.cfg") -ne 'settings'){throw 'Unrelated files changed.'}
    'Offline mixed: 3 server mods and 1 client plugin, interrupted publication rollback, version-specific metadata, 2 disabled-action refusals, 3 restore refusals, ordered recovery and preservation passed.'
}
function Test-SptUpgrade {
    $game="$fixture\Games\Upgrade"
    New-SptClientFixture $game
    $profile=@{FolderPath=$game}
    $roots=Get-EccSptRoots $profile
    $common=@{EccRoot=$fixture;Prefix='Upgrade';Revision='E'*64}
    $policy=$common.Clone()
    $policy.CanApply={$true}
    $expected=@{}
    foreach($path in "$game\BepInEx\plugins\Unrelated.dll","$game\BepInEx\plugins\spt\spt-core.dll","$game\BepInEx\config\example.cfg"){
        $expected[$path]=Get-EccModHash $path
    }
    $projectId=701
    $old=@{id=16932;version='5.0.1';bytes=19687}
    $new=@{id=17612;version='5.1.0';bytes=19305}
    if($PublicUpgrade){$project=Get-SptForgeMod $projectId}
    foreach($release in $old,$new){
        $number=$release.id
        $archivePath="$fixture\$projectId-$number.zip"
        if($PublicUpgrade){
            $file=$project.versions|Where-Object id -eq $number
            if($file.version -ne $release.version -or $file.content_length -ne $release.bytes -or
               $file.builds.verification_status -notcontains 'passed'){throw 'Pinned release metadata changed.'}
            $transfer="$forgeCache\$([guid]::NewGuid().ToString('N')).zip"
            $meta=Save-SptForgeArchive @{modId=$projectId;versionId=$number} $transfer
            [IO.File]::Move($transfer,$archivePath)
            if($meta.required.Count -ne 1 -or $meta.required[0] -ne 3135){throw 'Verify dependencies before running this fixture.'}
            if($meta.version -ne $release.version -or $meta.size -ne $release.bytes){throw 'Forge metadata changed during transfer.'}
            "FOV Fix $($meta.version), ID $number, $($meta.size) bytes, calculated SHA256 $($meta.hash), provider digest $([bool]$file.sha256)."
        }else{
            $zip=[IO.Compression.ZipFile]::Open($archivePath,'Create')
            try{
                $writer=[IO.StreamWriter]::new($zip.CreateEntry('BepInEx/plugins/Fixture/Fixture.dll').Open())
                try{$writer.Write('inert '+$release.version)}finally{$writer.Dispose()}
            }finally{$zip.Dispose()}
            $meta=@{hash=(Get-EccModHash $archivePath);spt='~4.1';size=[IO.FileInfo]::new($archivePath).Length;name='Offline fixture';required=@(3135)}
        }
        if(Get-SptVersionWarning $roots.ServerVersion $meta.spt){throw 'Unresolved release compatibility.'}
        $release.Metadata=$meta
        $stage=Invoke-EccModStage -EccRoot $fixture -StageRoot $stageRoot -Kind Zip -Source $archivePath -ExpectedBytes $meta.size -Sha256 $meta.hash
        try{
            "Verified $($release.version), SPT $($meta.spt), $($stage.Files.Count) files, $($stage.ExpandedBytes) uncompressed bytes."
            if($stage.Files.Count -gt 20){throw 'Unexpected package layout.'}
            $policy.SptConstraint=$meta.spt
            $policy.Digest=$meta.hash
            $policy.Name=$meta.name
            $policy.Fika=$meta.fika
            $policy.Required=$meta.required
            $plan=Get-SptArchivePlan $stage $roots $policy $projectId $number
            $release.Parts=@{}
            $release.Hashes=@{}
            foreach($side in $plan.Parts.Keys){
                $part=$plan.Parts[$side]
                $release.Parts[$side]=@{Root=$part.Root;Top=$part.Top}
                foreach($f in $part.Package.Files){
                    $dest=Get-EccModTarget $fixture $part.Root "Spt$side"
                    $release.Hashes[(LocalPath "$dest\$($f.TargetPath)") ]=$f.Sha256
                }
            }
            "Layout $($plan.Preview.layout). Entry points $($release.Parts.Values.Top -join ', ')."
        }finally{Remove-EccModStage $fixture $stageRoot}
    }
    if($old.Metadata.hash -eq $new.Metadata.hash){throw 'Expected distinct releases.'}
    function Assert-UpgradeState($release){
        foreach($path in $expected.Keys){
            if((Get-EccModHash $path) -ne $expected[$path]){throw 'Unrelated client content changed.'}
        }
        foreach($path in @($old.Hashes.Keys)+@($new.Hashes.Keys)){
            if($release -and $release.Hashes.ContainsKey($path)){
                if((Get-EccModHash $path) -ne $release.Hashes[$path]){throw 'Published bytes do not match staged release.'}
            }elseif([IO.File]::Exists($path)){throw 'Unexpected release residue.'}
        }
        $inventory=Invoke-SptMods @{op='List'} $profile $fixture $policy
        if($release){
            foreach($side in $release.Parts.Keys){
                $part=$release.Parts[$side]
                $found=@($inventory.installed|Where-Object {$_.scope -eq $side -and $_.folder -eq $part.Top -and $_.enabled})
                if($found.Count -ne 1){throw 'Installed inventory missing after re-open.'}
            }
        }
    }
    function Install-UpgradeRelease($release,[switch]$Cancel){
        $meta=$release.Metadata
        $policy.SptConstraint=$meta.spt
        $policy.Digest=$meta.hash
        $policy.Name=$meta.name
        $policy.Fika=$meta.fika
        $policy.Required=$meta.required
        $request=@{op='PreviewInstall';modId=$projectId;versionId=$release.id}
        $review=Invoke-SptMods $request $profile $fixture $policy
        if($review.preview.versionWarning -notlike '*3135*'){throw 'Missing dependency warning.'}
        $request.previewToken=$review.preview.token
        $request.confirmClient=$true
        $request.op='Install'
        $signal=@{Stop=$false}
        if($Cancel){
            $policy.Progress={param($stage,$done,$total) if($stage -eq 'Preparing files' -and $done -gt 0){$signal.Stop=$true}}
            $policy.Cancelled={$signal.Stop}
        }
        try{
            $null=Invoke-SptMods $request $profile $fixture $policy
            if($Cancel){throw 'Expected cancellation during publication.'}
        }catch [OperationCanceledException]{
            if(!$Cancel -or !$signal.Stop){throw}
        }finally{$policy.Progress=$null;$policy.Cancelled=$null}
        if($Cancel){Assert-UpgradeState $null;return}
        Assert-UpgradeState $release
    }
    function Restore-UpgradeRelease($release){
        foreach($side in 'Client','Server'){
            if(!$release.Parts[$side]){continue}
            $root=$release.Parts[$side].Root
            $receipts=@(Get-EccModHistory @common -GameRoot $root -Kind "Spt$side"|Where-Object {
                $_.CanRestore -and $_.Packages[0].ProjectId -eq $projectId -and $_.Packages[0].FileId -eq $release.id
            })
            if($receipts.Count -ne 1){throw 'Ambiguous receipt selection.'}
            $null=Invoke-EccModTransaction @common -GameRoot $root -Kind "Spt$side" -RestoreId $receipts[0].Id -ReceiptHash $receipts[0].ReceiptHash -CanApply $policy.CanApply
        }
        Assert-UpgradeState $null
    }
    Install-UpgradeRelease $old
    try{Install-UpgradeRelease $new;throw 'An existing installation could be overwritten.'}
    catch [IO.InvalidDataException]{if($_.Exception.Message -notlike '*already exists*'){throw}}
    Assert-UpgradeState $old
    Restore-UpgradeRelease $old
    Install-UpgradeRelease $new -Cancel
    Install-UpgradeRelease $old
    'Conflict refused. Cancelled new release during file preparation. Prior release recovered from its verified ZIP.'
    Restore-UpgradeRelease $old
    Install-UpgradeRelease $new
    Restore-UpgradeRelease $new
    Install-UpgradeRelease $old
    "PASS receipt restore and install $($old.version) -> $($new.version) -> $($old.version). Reopened inventory and staged file hashes matched each time. Unrelated plugin, core and settings preserved. Required project 3135 disclosed, no loader executed."
}
try{
    [void][IO.Directory]::CreateDirectory($fixture)
    [void][IO.Directory]::CreateDirectory("$fixture\Desktop")
    [void][IO.Directory]::CreateDirectory($forgeCache)
    foreach($part in 'WorkerTiming','SptForge'){Copy-Item -LiteralPath "$PSScriptRoot\$part.ps1" -Destination "$fixture\Desktop"}
    . "$fixture\Desktop\WorkerTiming.ps1" -StorageOnly -PortableRoot $fixture
    . "$fixture\Desktop\SptForge.ps1"
    if($PublicUpgrade){Test-SptUpgrade;return}
    if($PublicForge){
        $landing=Invoke-SptForge @{op='Search';page=1}
        if(!$landing.items.Count){throw 'Empty public Forge landing page.'}
        "Listing: $($landing.items.Count) projects. First ID $($landing.items[0].id). Teasers $(@($landing.items|Where-Object summary).Count). Thumbnails $(@($landing.items|Where-Object thumbnail).Count)."
        $search=Invoke-SptForge @{op='Search';page=1;query='Skipper'}
        if(1343 -notin $search.items.id){throw 'Skipper missing from public search.'}
        $details=Invoke-SptForge @{op='Versions';modId=1343}
        $release=$details.versions|Where-Object id -eq 14581
        if(!$release -or $release.restricted -or !$details.description){throw 'Pinned public test release or description unavailable.'}
        "Search and versions: Skipper 1343, release $($release.version), file 14581, $($details.description.Length) description characters."
        $sain=Invoke-SptForge @{op='Versions';modId=791}
        $dependencies=($sain.versions|Where-Object id -eq 15192).required
        if(827 -notin $dependencies.id -or 902 -notin $dependencies.id){throw 'Dependency metadata missing for SAIN 15192.'}
        "Dependency lookup: SAIN 15192 requires $($dependencies.id -join ', ')."
        $project=Get-SptForgeMod 1343
        $file=$project.versions|Where-Object id -eq 14581
        if($file.version -ne '1.1.5' -or $file.content_length -ne 5511 -or $file.builds.verification_status -notcontains 'passed'){throw 'Pinned public release metadata changed.'}
        $metadata=Save-SptForgeArchive @{modId=1343;versionId=14581} $archive
        "Transfer: $($metadata.size) bytes. SHA256 $($metadata.hash). Provider hash supplied: $([bool]$file.sha256)."
        $stage=Invoke-EccModStage -EccRoot $fixture -StageRoot $stageRoot -Kind Zip -Source $archive -ExpectedBytes $metadata.size -Sha256 $metadata.hash
        "Staging: $($stage.Files.Count) entries, $($stage.ExpandedBytes) expanded bytes. Layout $($stage.Files.RelativePath -join ', ')."
        Remove-EccModStage $fixture $stageRoot
    }else{
        $metadata=Test-SptForgeOffline
        'Offline: description fallback, thumbnail filtering, dependency lookup, unsupported archive and checksum failures passed.'
    }
    [IO.File]::Move($archive,"$fixture\1343-14581.zip")
    Test-SptClientLifecycle $metadata
    if(!$PublicForge){Test-SptUpgrade;Test-SptMixedDependencies}
}finally{
    $full=[IO.Path]::GetFullPath($fixture)
    if([IO.Path]::GetDirectoryName($full) -eq $PSScriptRoot -and [IO.Path]::GetFileName($full) -match '^ecc-phase10-spt-[a-f0-9]{32}$' -and [IO.Directory]::Exists($full)){
        [IO.Directory]::Delete($full,$true)
    }
}
