# Dot-sourced by GameToolsBridge. Local checks every existing path component.
function Assert-SptName([string]$name){
    if(!$name -or $name -match '[\\/:*?"<>|\x00-\x1f~]|[. ]\z|\A(?:CON|PRN|AUX|NUL|COM[0-9¹²³]|LPT[0-9¹²³]) *(?:\.|\z)'){
        Refuse 'Invalid SPT mod path.'
    }
    $null=Resolve-EccModRelativePath $name
}
function Get-EccSptRoots($profile){
    $base=Local $profile.FolderPath
    $servers=@(foreach($candidate in $base,"$base\SPT_Runtime","$base\SPT"){
        if([IO.File]::Exists((Local "$candidate\SPT.Server.exe"))){$candidate}
    })
    if($servers.Count -ne 1){Refuse 'Choose one SPT installation with a single SPT.Server.exe in the root, SPT or SPT_Runtime.'}
    $runtime=$servers[0]
    $paths=@($base)
    if($runtime -eq $base -and [IO.Path]::GetFileName($base) -in 'SPT','SPT_Runtime'){
        $paths+=[IO.Path]::GetDirectoryName($base)
    }
    $clients=@(foreach($path in $paths){
        if([IO.File]::Exists((Local "$path\EscapeFromTarkov.exe")) -and
            [IO.File]::Exists((Local "$path\BepInEx\plugins\spt\spt-core.dll"))){$path}
    })
    if($clients.Count -gt 1){Refuse 'Multiple SPT clients found. Choose one installation.'}
    $client=$role=$clientTarget=$serverVersion=''
    if($clients.Count){
        $client=$clients[0]
        $clientTarget=Local "$client\BepInEx\plugins"
        $role=if([IO.File]::Exists((Local "$client\FikaHeadlessManager.exe")) -or
                 [IO.File]::Exists((Local "$clientTarget\Fika.Headless.dll")) -or
                 [IO.File]::Exists((Local "$clientTarget\Fika\Fika.Headless.dll"))){'Headless'}else{'Client'}
    }
    foreach($file in 'SPT.Server.exe','SPT.Server.dll'){
        $binary=Local "$runtime\$file"
        if(![IO.File]::Exists($binary)){continue}
        $info=[Diagnostics.FileVersionInfo]::GetVersionInfo($binary)
        if($info.ProductVersion -match '^([1-9]\d?\.\d+\.\d+)(?:[+.-]|$)'){$serverVersion=$Matches[1];break}
        if($file -eq 'SPT.Server.dll'){
            # Some managed builds omit the Windows version resource. Read
            # assembly metadata only. Never load an assembly into the worker.
            try{
                $assemblyVersion=[Reflection.AssemblyName]::GetAssemblyName($binary).Version
                if($assemblyVersion.Major -ge 3){$serverVersion=$assemblyVersion.ToString(3)}
            }catch [BadImageFormatException]{}
        }
    }
    @{ServerRoot=$runtime;ClientRoot=$client;ClientRole=$role;ServerVersion=$serverVersion
      ServerTarget=(Local "$runtime\user\mods");ClientTarget=$clientTarget}
}
function Assert-EccSptStopped($roots){
    foreach($name in 'SPT.Server','SPT.Launcher','EscapeFromTarkov','FikaHeadlessManager'){
        foreach($process in [Diagnostics.Process]::GetProcessesByName($name)){
            try{
                $path=$process.MainModule.FileName
                if(!$path){Refuse 'Close SPT, the game and Fika. ECC cannot verify their process paths.'}
                if([IO.Path]::GetDirectoryName($path) -in $roots.ServerRoot,$roots.ClientRoot){
                    Refuse 'Stop the server, launcher, game and headless client before changing mods.'
                }
            }finally{$process.Dispose()}
        }
    }
}
function Get-SptVersionWarning([string]$detected,[string]$constraint){
    if(!$detected -or !$constraint){return 'SPT version compatibility is unknown. Check the release requirements before installing.'}
    if($constraint.Trim() -match '^([~^])\s*v?(\d+\.\d+)$'){$constraint=$Matches[1]+$Matches[2]+'.0'}
    if($constraint.Trim() -match '^(\^|~|>=|<=|>|<|=)\s*v?(\d+\.\d+\.\d+)$'){
        $current=[version]$detected
        $target=[version]$Matches[2]
        $allowed=switch($Matches[1]){
            '>=' {$current -ge $target}
            '<=' {$current -le $target}
            '>'  {$current -gt $target}
            '<'  {$current -lt $target}
            '='  {$current -eq $target}
            '^'  {$current -ge $target -and $current.Major -eq $target.Major}
            '~'  {$current -ge $target -and $current.Major -eq $target.Major -and $current.Minor -eq $target.Minor}
        }
        if(!$allowed){Refuse 'This release targets a different SPT version. Choose a compatible release.'}
        return ''
    }
    if($constraint.Trim() -notmatch '^v?(\d+)\.(\d+|x|\*)(?:\.(\d+|x|\*))?$'){
        return "Check the Forge requirement $constraint against SPT $detected before installing."
    }
    $parts=$detected.Split('.')
    foreach($i in 1..3){
        if($Matches[$i] -and $Matches[$i] -notin 'x','*' -and $Matches[$i] -ne $parts[$i-1]){
            Refuse 'This release targets a different SPT version. Choose a compatible release.'
        }
    }
    return ''
}
function Test-SptProtected([string]$name){
    $name -match '^(?:spt|spt_runtime|aki|bepinex|user|core|patchers|config|plugins)$|^(?:spt-core|spt-prepatch|spt\.server|fika|fikaheadlessmanager)(?:$|[._-])|^(?:spt|aki|bepinex|core)\.dll$'
}
function Get-SptComponent($file){
    # Read resource tables and the assembly name only. Never import game code.
    $version=$author=$product=$origin=''
    try{
        $path=Local $file.FullName
        if($path -ne $file.FullName){return}
        $info=[Diagnostics.FileVersionInfo]::GetVersionInfo($path)
        foreach($field in 'ProductVersion','FileVersion'){
            if($info.$field -match '^\s*v?(\d+(?:\.\d+){1,3}(?:-[A-Za-z0-9.-]+)?)(?:\+[\w.-]+)?\s*$' -and $Matches[1].Length -le 80){
                $version=$Matches[1];$origin=$field;break
            }
        }
        foreach($field in 'ProductName','CompanyName'){
            $value=([string]$info.$field).Trim()
            if($value.Length -le 128 -and $value -notmatch '[\x00-\x1f]'){
                if($field -eq 'ProductName'){$product=$value}else{$author=$value}
            }
        }
        if(!$version -and $file.Extension -eq '.dll'){
            $version=[Reflection.AssemblyName]::GetAssemblyName($path).Version.ToString()
            $origin='AssemblyVersion'
        }
    }catch{Write-Verbose 'SPT file has no readable version metadata.'}
    if($version -match '^0(?:\.0)+$'){$version=$origin=''}
    @{file=$file.Name;product=$product;author=$author;version=$version;origin=$origin}
}
function Get-SptUnitMetadata($item){
    $components=[Collections.Generic.List[object]]::new()
    $package=$null
    $projectConflict=$false
    $review=''
    $partial=$false
    $size=0L
    $protected=Test-SptProtected $item.Name
    if($item -is [IO.DirectoryInfo]){
        $queue=[Collections.Generic.Queue[IO.DirectoryInfo]]::new()
        $queue.Enqueue($item)
        $visited=0
        try{
            while($queue.Count -and $visited -lt 2048){
                foreach($entry in $queue.Dequeue().EnumerateFileSystemInfos()){
                    if(++$visited -ge 2048){$partial=$true;break}
                    if($entry.Attributes -band [IO.FileAttributes]::ReparsePoint){$partial=$true;continue}
                    if($entry -is [IO.DirectoryInfo]){$queue.Enqueue($entry);continue}
                    $size+=$entry.Length
                    if($entry.Extension -in '.dll','.exe' -and (Test-SptProtected $entry.Name)){$protected=$true}
                    if($entry.Extension -eq '.dll'){
                        if($components.Count -ge 32){$partial=$true;continue}
                        $component=Get-SptComponent $entry
                        if($component){
                            $component.file=$entry.FullName.Substring($item.FullName.Length+1)
                            $components.Add($component)
                        }else{$partial=$true}
                    }elseif($entry.DirectoryName -eq $item.FullName -and $entry.Name -eq 'package.json'){
                        try{
                            $bytes=Read-EccModBytes $entry.FullName 256KB
                            $json=[Text.UTF8Encoding]::new($false,$true).GetString($bytes).TrimStart([char]0xfeff).Trim()
                            if(!$json.StartsWith('{')){throw 'Expected a package object.'}
                            $package=ConvertFrom-Json -InputObject $json -ErrorAction Stop
                        }catch{
                            $review='Unreadable package.json. Verify the project and version manually.'
                            Write-Verbose "SPT package metadata unavailable for $($item.Name) ($($_.Exception.GetType().Name))."
                        }
                    }
                }
            }
        }catch{$partial=$true}
    }else{
        $size=$item.Length
        $component=Get-SptComponent $item
        if($component){$components.Add($component)}else{$partial=$true}
    }
    $version=$author=$source=$origin=$project=''
    if($components.Count -eq 1){
        $version=$components[0].version
        $author=$components[0].author
        $origin=$components[0].origin
    }
    if($package.version -is [string] -and $package.version -cmatch '\Av?\d+(?:\.\d+){1,3}(?:[-+][\w.+-]{1,48})?\z' -and $package.version.Length -le 80){
        $version=$package.version
        $origin='package.json'
    }elseif($review -or ($null -ne $package -and $package.PSObject.Properties['version'])){
        $version=$origin=''
        if(!$review){$review='Invalid package version. Compare manually using the component details.'}
    }elseif($components.Count -gt 1){
        $review='Multiple DLLs without a package version. Compare components manually.'
    }
    if($package.author -is [string] -and $package.author -match '\A[^<>\x00-\x1f]{1,96}\z'){$author=$package.author}
    foreach($link in $package.homepage,$package.url,$package.repository,$package.repository.url){
        if($link -is [string] -and $link -cmatch '\Ahttps://sp-mod\.com/mod/([1-9][0-9]{0,9})/[a-zA-Z0-9_-]{1,160}/?\z'){
            if($project -and $project -ne $Matches[1]){
                $project=$source=''
                $projectConflict=$true
                $review=($review+' Conflicting Forge project links. Confirm the author and project manually.').Trim()
                break
            }
            $source=$link;$project=$Matches[1]
        }
    }
    # These are search terms, never package identities or permission to overwrite files.
    $query=''
    if(!$protected -and !$partial){
        $files=@($components | ForEach-Object {$_.file})
        if($item.Name -in 'SAIN','Solarint-SAIN-ServerMod' -and $files -match '^(?:SAIN|SAIN[-.]ServerMod|Solarint[-.]SAIN(?:[-.]ServerMod)?)\.dll$'){$query='SAIN'}
        elseif($item.Name -in 'DrakiaXYZ-Waypoints','DrakiaXYZ-Waypoints.dll' -and $files -match '^DrakiaXYZ[.-]Waypoints\.dll$'){$query='Waypoints'}
        elseif($item.Name -in 'DrakiaXYZ-BigBrain','DrakiaXYZ-BigBrain.dll' -and $files -match '^DrakiaXYZ[.-]BigBrain\.dll$'){$query='BigBrain'}
        elseif($package.name -is [string] -and $package.name -match '\A[\p{L}\p{N}][\p{L}\p{N} ._-]{1,99}\z'){$query=$package.name.Trim()}
    }
    if($partial){$size=$null}
    if($partial -or $protected){$project=$source=''}
    @{components=$components.ToArray();version=$version;versionSource=$origin;author=$author;searchName=$query;size=$size
      source=$source;projectId=$project;projectConflict=$projectConflict;receiptVerified=$false;partial=$partial;protected=$protected;review=$review}
}
function Get-SptArchivePlan($stage,$roots,$policy,$id,$version){
    $parts=@{}
    $wrapper=$null
    foreach($file in $stage.Files){
        $path=$file.RelativePath
        if($path -match '^(?:[^\\]+\\)?(?:readme|license|changelog)(?:\.(?:md|txt))?$'){continue}
        # A bare DLL or a bare DLL folder could belong to either loader.
        if($path -match '^(?:(?<wrapper>[^\\]+)\\)??(?<base>(?:(?:SPT_Runtime|SPT)\\)?user\\mods|BepInEx\\plugins)\\(?<relative>.+)$'){
            $prefix=[string]$Matches.wrapper
            $source=$Matches.base
            $relative=$Matches.relative
            $kind=if($source -eq 'BepInEx\plugins'){'Client'}else{'Server'}
            if($prefix -in 'SPT','SPT_Runtime','BepInEx','user','mods','plugins','patchers','config'){
                Refuse 'Unsupported nested SPT layout. Review the archive manually.'
            }
        }else{Refuse 'Use a ZIP with explicit user/mods or BepInEx/plugins paths. Ambiguous files and patchers require manual review.'}
        if($null -eq $wrapper){$wrapper=$prefix}
        if($wrapper -cne $prefix){Refuse 'The ZIP contains multiple install roots. Review it manually.'}
        $null=Assert-EccModFile "Spt$kind" $relative
        $top=$relative.Split('\')[0]
        if((Test-SptProtected $top) -or ($relative -match '\.dll$' -and (Test-SptProtected ([IO.Path]::GetFileName($relative)))) -or $relative -match '\.(?:exe|cmd|bat|ps1|vbs|msi|scr)$'){
            Refuse 'This package includes protected components or a separate installer. Follow the publisher instructions.'
        }
        if(!$parts[$kind]){
            $root=if($kind -eq 'Server'){$roots.ServerRoot}else{$roots.ClientRoot}
            if(!$root){Refuse 'This release requires the matching SPT game client with EscapeFromTarkov.exe and BepInEx/plugins/spt/spt-core.dll.'}
            $target=Get-EccModTarget $policy.EccRoot $root "Spt$kind"
            $claims=Get-EccLocalModClaims $policy.EccRoot $root "Spt$kind"
            Assert-EccModDestination $claims $target $top
            $disabled=if($kind -eq 'Server'){"$root\user\ECC-disabled-mods"}else{"$root\BepInEx\ECC-disabled-plugins"}
            $portable=Get-EccSptDisabled $policy.EccRoot $root "Spt$kind"
            $state=Get-EccSptToggleState $policy.EccRoot $root "Spt$kind" $top $portable
            if($state -and [IO.File]::Exists($state)){Refuse 'Resolve the disabled SPT mod in the selected library before installing.'}
            foreach($candidate in "$target\$top","$disabled\$top","$portable\$top"){
                $safe=Local $candidate
                if([IO.Directory]::Exists($safe) -or [IO.File]::Exists($safe)){Refuse 'This mod or plugin already exists. Existing files and settings are protected.'}
            }
            $parts[$kind]=@{Root=$root;Source=$source;Top=$top;Target="$target\$top";Loader=$false
                Package=@{StageRoot=$stage.StageRoot;Files=[Collections.Generic.List[object]]::new()
                    ProjectId=$id;FileId=$version;Name=$policy.Name;Required=@($policy.Required|Where-Object {$_})}}
        }
        $part=$parts[$kind]
        if($part.Top -cne $top -or $part.Source -ne $source){Refuse 'Multiple mods for one loader require separate installation and review.'}
        if($kind -eq 'Server' -and $relative -notmatch '^[^\\]+\\'){Refuse 'Server mods must be in their own folder under user/mods.'}
        if($relative -match '\.dll$' -or ($kind -eq 'Server' -and $relative -match '^[^\\]+\\package\.json$')){$part.Loader=$true}
        $part.Package.Files.Add(@{RelativePath=$path;TargetPath=$relative;Bytes=$file.Bytes;Sha256=$file.Sha256})
    }
    if(!$parts.Count -or ($parts.Values|Where-Object {!$_.Loader})){Refuse 'No supported mod entry point found. Review the server and client folders.'}
    $layout=if($parts.Count -eq 2){'Mixed'}elseif($parts.Server){'Server'}else{'Client'}
    $warning=Get-SptVersionWarning $roots.ServerVersion $policy.SptConstraint
    if($roots.ClientRole -eq 'Headless' -and $policy.Fika -eq 'incompatible'){
        Refuse 'The Forge marks this release incompatible with Fika. Select a compatible release for this headless installation.'
    }
    if($roots.ClientRole -eq 'Headless' -and $policy.Fika -ne 'compatible'){
        $warning=($warning+' Fika compatibility unconfirmed. Check headless requirements before installation.').Trim()
    }
    if($policy.Required.Count){
        $warning=($warning+' Verify required Forge projects before installation. IDs '+($policy.Required -join ', ')+'.').Trim()
    }
    $preview=[ordered]@{layout=$layout;serverTarget=[string]$parts.Server.Target;clientTarget=[string]$parts.Client.Target
        clientRole=$roots.ClientRole;serverFiles=$parts.Server.Package.Files.Count;clientFiles=$parts.Client.Package.Files.Count
        versionWarning=$warning;serverVersion=$roots.ServerVersion}
    $key=($preview|ConvertTo-Json -Compress)+"|$($policy.Prefix)|$($policy.Revision)|$id|$version|$($policy.Digest)|$($policy.SptConstraint)|$($policy.Fika)"
    $hash=[Security.Cryptography.SHA256]::Create()
    try{$preview.token=[BitConverter]::ToString($hash.ComputeHash([Text.Encoding]::UTF8.GetBytes($key))).Replace('-','')}
    finally{$hash.Dispose()}
    @{Parts=$parts;Preview=$preview}
}
function Install-SptArchive($request,$cacheRoot,$roots,$Policy){
    $id=[string]$request.modId
    $version=[string]$request.versionId
    if($id -notmatch '\A[1-9][0-9]{0,18}\z' -or $version -notmatch '\A[1-9][0-9]{0,18}\z'){Refuse 'Invalid SPT download selection.'}
    if(!$Policy -or $Policy.Digest -notmatch '\A[a-f0-9]{64}\z'){Refuse 'Missing or invalid download receipt. Download the release again.'}
    $archive=Local "$cacheRoot\$id-$version.zip"
    $base=$Policy.EccRoot
    $location="$base\Requirements\GameWork\ModStaging\$([guid]::NewGuid().ToString('N'))"
    $copyProgress=$publishProgress=$null
    if($Policy.Progress){
        $copyProgress={param($done,$total) & $Policy.Progress 'Staging bytes' $done $total}
        $publishProgress={param($done,$total) & $Policy.Progress 'Preparing files' $done $total}
    }
    $staged=Invoke-EccModStage -EccRoot $base -StageRoot $location -Source $archive -Kind Zip -Sha256 $Policy.Digest -Progress $copyProgress -Cancelled $Policy.Cancelled
    try{
        $plan=Get-SptArchivePlan $staged $roots $Policy $id $version
        if($request.op -eq 'PreviewInstall'){return $plan.Preview}
        if($request.previewToken -isnot [string] -or $request.previewToken -cne $plan.Preview.token){Refuse 'The package or destination changed. Preview it again.'}
        if($plan.Parts.Client -and ($request.confirmClient -isnot [bool] -or !$request.confirmClient)){
            Refuse 'Confirm the client installation and check the plugin is appropriate for this client.'
        }
        $common=@{EccRoot=$base;Prefix=$Policy.Prefix;Revision=$Policy.Revision
            CanApply={Assert-EccSptStopped $roots; & $Policy.CanApply}}
        $server=$null
        try{
            foreach($type in 'Server','Client'){
                $part=$plan.Parts[$type]
                if(!$part){continue}
                $tx=Invoke-EccModTransaction @common -GameRoot $part.Root -Kind "Spt$type" -Stage $part.Package -Progress $publishProgress -Cancelled $Policy.Cancelled
                if($type -eq 'Server'){$server=$tx}
            }
        }catch{
            $failure=$_.Exception
            if($server){
                try{Invoke-EccModTransaction @common -GameRoot $roots.ServerRoot -Kind SptServer -RestoreId $server.Id -ReceiptHash $server.ReceiptHash}
                catch{Refuse 'Mixed installation interrupted. Server rollback needs manual review. Check History before restarting.'}
            }
            throw $failure
        }
        $Policy.Transaction=$tx
        "Installed $($plan.Preview.layout) files. Restart the affected SPT components to load them."
    }finally{
        try{Remove-EccModStage $base $location}
        catch{Complete-EccSpan 'Remove-EccModStage' ([Diagnostics.Stopwatch]::StartNew()) $true}
    }
}
function Assert-SptCanDisable($roots,$policy,$scope,$folder){
    # A directory label alone is never a Forge identity. Only check paths in
    # authenticated receipts for projects required by another installed mod.
    $query=@{EccRoot=$policy.EccRoot;Prefix=$policy.Prefix;Revision=$policy.Revision}
    $history=@(
        Get-EccModHistory @query -GameRoot $roots.ServerRoot -Kind SptServer
        if($roots.ClientRoot){Get-EccModHistory @query -GameRoot $roots.ClientRoot -Kind SptClient}
    )
    $required=@{}
    foreach($entry in $history){
        if($entry.Status -eq 'Interrupted'){Refuse 'Resolve the interrupted mod change before disabling mods.'}
        if($entry.Status -ne 'Installed'){continue}
        foreach($package in $entry.Packages){
            foreach($id in $package.Required){$required[[string]$id]=$true}
        }
    }
    if(!$required.Count){return}
    $kind=if($scope -eq 'Server'){'SptServer'}else{'SptClient'}
    $store=Get-EccModStore @query
    foreach($entry in $history){
        if($entry.Kind -ne $kind -or $entry.Status -ne 'Installed' -or
           !($entry.Packages|Where-Object {$required.ContainsKey([string]$_.ProjectId)})){continue}
        if($entry.Id -cnotmatch '\A[a-f0-9]{32}\z'){Refuse 'Invalid mod history ID. Check Downloads.'}
        $bytes=Read-EccModBytes "$(Get-EccModReceiptFolder $store $entry.Id)\receipt.json" 16MB
        $sha=[Security.Cryptography.SHA256]::Create()
        try{$digest=[BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-','')}finally{$sha.Dispose()}
        if($digest -ne $entry.ReceiptHash){Refuse 'The dependency receipt changed. Review Downloads before continuing.'}
        $record=ConvertFrom-Json -InputObject ([Text.Encoding]::UTF8.GetString($bytes))
        foreach($file in $record.Files){
            if($file.Path.Split('\')[0] -eq $folder){Refuse 'Another installed mod requires this project. Restore dependent changes in Downloads before disabling it.'}
        }
    }
}
function Set-SptReceiptLinks($installed,$roots,$policy){
    if(!$policy.EccRoot -or !$installed.Count){return}
    $lock=$sha=$null
    $timer=[Diagnostics.Stopwatch]::StartNew()
    $failed=$false
    try{
        $store=Get-EccModStore $policy.EccRoot $policy.Prefix $policy.Revision
        if(![IO.File]::Exists("$store\history.dat")){return}
        $failed=$true
        $lock=[IO.File]::Open((LocalPath "$store\.lock"),'Open','Read','None')
        [Ecc.ModStageIO]::EnsureRegular($lock)
        $history=Read-EccModIndex $store
        $scopes=@{SptServer=Get-EccModScope $policy.EccRoot $roots.ServerRoot}
        if($roots.ClientRoot){$scopes.SptClient=Get-EccModScope $policy.EccRoot $roots.ClientRoot}
        $sha=[Security.Cryptography.SHA256]::Create()
        $claims=@{}
        $remaining=16MB
        foreach($entry in $history.Rows){
            if($entry.Status -eq 'Interrupted'){return}
            if($entry.Status -ne 'Installed' -or !$scopes.ContainsKey($entry.Kind) -or $entry.Scope -ne $scopes[$entry.Kind]){continue}
            if($entry.Id -cnotmatch '\A[a-f0-9]{32}\z'){return}
            $data=Read-EccModBytes "$(Get-EccModReceiptFolder $store $entry.Id)\receipt.json" $remaining
            $remaining-=$data.Length
            if([BitConverter]::ToString($sha.ComputeHash($data)).Replace('-','') -ne $entry.ReceiptHash){return}
            $record=ConvertFrom-Json -InputObject ([Text.Encoding]::UTF8.GetString($data)) -ErrorAction Stop
            if($record.Id -cne $entry.Id -or $record.Prefix -ne $policy.Prefix -or $record.Kind -ne $entry.Kind -or
               $record.Scope -ne $entry.Scope -or $record.Revision -ne $entry.Revision -or
               !$record.Files.Count -or $record.Files.Count -ne $entry.Files){return}
            if($record.Packages.Count -ne 1 -or $entry.Packages.Count -ne 1){continue}
            $id=[string]$record.Packages[0].ProjectId
            if($id -cnotmatch '\A[1-9][0-9]{0,9}\z' -or $id -cne [string]$entry.Packages[0].ProjectId){continue}
            $folder=$record.Files[0].Path.Split('\')[0]
            $key="$($entry.Kind)/$folder"
            if($claims.ContainsKey($key)){$claims[$key]=$null;continue}
            $hashes=@{}
            foreach($file in $record.Files){
                if($file.Path.Split('\')[0] -ne $folder){return}
                if($file.Path -match '\.dll\z' -or $file.Path -eq "$folder\package.json"){$hashes.Add($file.Path,$file.After)}
            }
            $claims[$key]=@{Id=$id;Hashes=$hashes}
        }
        # Verify only entry points discovered by the local scan. Never open a game
        # path supplied by a receipt, or repeatedly hash bulk assets on refresh.
        $remaining=32MB
        foreach($unit in $installed){
            if(!$unit.enabled -or $unit.protected -or $unit.partial -or $unit.projectConflict){continue}
            $kind=if($unit.scope -eq 'Server'){'SptServer'}else{'SptClient'}
            $claim=$claims["$kind/$($unit.folder)"]
            if(!$claim){continue}
            if($unit.projectId -and $unit.projectId -ne $claim.Id){
                $unit.source=$unit.projectId=''
                $unit.projectConflict=$true
                $unit.review=($unit.review+' Conflicting Forge links in package and receipt. Verify the project manually.').Trim()
                continue
            }
            $files=@{}
            if([IO.Directory]::Exists($unit.target)){
                foreach($component in $unit.components){$files["$($unit.folder)\$($component.file)"]="$($unit.target)\$($component.file)"}
                if([IO.File]::Exists("$($unit.target)\package.json")){$files["$($unit.folder)\package.json"]="$($unit.target)\package.json"}
            }else{$files[$unit.folder]=$unit.target}
            $verified=$files.Count -gt 0 -and $files.Count -eq $claim.Hashes.Count
            foreach($path in $files.Keys){
                if(!$verified){break}
                $length=[IO.FileInfo]::new((LocalPath $files[$path])).Length
                if(!$claim.Hashes[$path] -or $length -gt $remaining){$verified=$false;break}
                $remaining-=$length
                if((Get-EccModHash $files[$path]) -ne $claim.Hashes[$path]){$verified=$false;break}
            }
            if($verified){$unit.projectId=$claim.Id;$unit.receiptVerified=$true}
            else{
                $unit.projectId=$unit.source=''
                $unit.review=($unit.review+' Entry points changed or exceeded the scan budget. Verify the installed release manually.').Trim()
            }
        }
        $failed=$false
    }catch{
        $failed=$_
        Write-Verbose "SPT receipt comparison unavailable ($($_.Exception.GetType().Name))."
    }
    finally{
        if($lock){$lock.Dispose()}
        if($sha){$sha.Dispose()}
        if($script:eccWork){Complete-EccSpan 'Set-SptReceiptLinks' $timer $failed}
    }
}
function Move-SptLibraryUnit($source,$target,$state,$disable,$policy){
    # Only a hash and the expected path live in ECC. A single rename commits
    # the change. After a crash, the original's location identifies the state.
    $traits=@{}
    $digest=Get-EccLocalModDigest $source $null $traits
    if($traits.protected){Refuse 'SPT and Fika components are protected.'}
    $parked=if($disable){$target}else{$source}
    if([IO.File]::Exists($state)){
        $record=ConvertFrom-Json -InputObject ([Text.Encoding]::UTF8.GetString((Read-EccModBytes $state 8192)))
        if($record.path -isnot [string] -or $record.path -ne $parked -or
           $record.hash -isnot [string] -or $record.hash -cne $digest.hash -or
           $record.isDirectory -isnot [bool] -or $record.isDirectory -ne $digest.isDirectory){
            Refuse 'The disabled mod location or contents changed. Review the original before continuing.'
        }
    }elseif(!$disable){Refuse 'This library entry has no matching ECC record. Review it manually.'}
    else{
        $null=[IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($state))
        $digest.path=$parked
        Write-EccModBytes $state ([Text.Encoding]::UTF8.GetBytes(($digest|ConvertTo-Json -Compress)))
    }
    try{
        Assert-EccModLease $policy.CanApply
        Move-EccLocalModEntry $source $target $digest
    }finally{
        # Failed disable or successful enable. Keep the record if the two
        # paths are ambiguous, or if either check cannot be completed.
        $active=if($disable){$source}else{$target}
        if((Test-EccLocalModEntry $active) -and !(Test-EccLocalModEntry $parked)){
            [IO.File]::Delete((LocalPath $state))
        }
    }
}
function Invoke-SptMods($request,$profile,$cacheRoot,$Policy){
    $roots=Get-EccSptRoots $profile
    $sets=@{Server=@{Active=$roots.ServerTarget;Disabled=(Get-EccSptDisabled $Policy.EccRoot $roots.ServerRoot SptServer);Legacy=(Local "$($roots.ServerRoot)\user\ECC-disabled-mods")}}
    if($roots.ClientRoot){
        $sets[$roots.ClientRole]=@{Active=$roots.ClientTarget;Disabled=(Get-EccSptDisabled $Policy.EccRoot $roots.ClientRoot SptClient);Legacy=(Local "$($roots.ClientRoot)\BepInEx\ECC-disabled-plugins")}
    }
    $message=''
    $preview=$null
    switch($request.op){
        List {}
        PreviewInstall {$preview=Install-SptArchive $request $cacheRoot $roots $Policy}
        Install {$message=Install-SptArchive $request $cacheRoot $roots $Policy}
        {$_ -in 'Enable','Disable'} {
            $scope=if($request.scope){[string]$request.scope}else{'Server'}
            if(!$sets.ContainsKey($scope)){Refuse 'The selected mod location is unavailable. Refresh installed mods.'}
            $folder=[string]$request.folder
            Assert-SptName $folder
            if(Test-SptProtected $folder){Refuse 'SPT and Fika components are protected.'}
            $from,$to=$sets[$scope].Active,$sets[$scope].Disabled
            $root=if($scope -eq 'Server'){$roots.ServerRoot}else{$roots.ClientRoot}
            $kind=if($scope -eq 'Server'){'SptServer'}else{'SptClient'}
            $claims=Get-EccLocalModClaims $Policy.EccRoot $root $kind
            Assert-EccModDestination $claims $from $folder
            $state=$null
            if([IO.Path]::GetPathRoot($to) -ne [IO.Path]::GetPathRoot($Policy.EccRoot)){
                $state=Get-EccSptToggleState $Policy.EccRoot $root $kind $folder $to
            }
            $legacy=Local "$($sets[$scope].Legacy)\$folder"
            if([IO.File]::Exists($legacy) -or [IO.Directory]::Exists($legacy)){
                if($request.op -ne 'Enable' -or ($state -and [IO.File]::Exists($state)) -or [IO.File]::Exists("$to\$folder") -or [IO.Directory]::Exists("$to\$folder")){Refuse 'A legacy disabled copy already exists. Review both locations.'}
                $state=$null
                $to=$sets[$scope].Legacy
            }
            if($request.op -eq 'Enable'){$from,$to=$to,$from}
            if([IO.Path]::GetPathRoot($from) -ne [IO.Path]::GetPathRoot($to)){Refuse 'Choose a disabled mod library on the same drive as the game. No backup or copy was made.'}
            $source=Local "$from\$folder"
            $target=Local "$to\$folder"
            if([IO.Directory]::Exists($target) -or [IO.File]::Exists($target)){Refuse 'Destination already exists.'}
            $dir=[IO.Directory]::Exists($source)
            if($dir){
                $inspection=Get-SptUnitMetadata ([IO.DirectoryInfo]::new($source))
                if($inspection.protected){Refuse 'SPT and Fika components are protected.'}
                if($inspection.partial){Refuse 'Incomplete inspection. Review the files manually.'}
            }
            if($scope -eq 'Server'){
                if(!$dir){Refuse 'Mod folder unavailable. Refresh the list.'}
            }elseif(!(Test-SptPluginUnit $source $dir)){Refuse 'Select one plugin DLL or a dedicated single-plugin folder.'}
            Assert-EccModLease $Policy.CanApply
            if($request.op -eq 'Disable'){Assert-SptCanDisable $roots $policy $scope $folder}
            Assert-EccSptStopped $roots
            if($request.reviewHash){[void](Get-ReviewedModContent $source $request.reviewHash)}
            [void][IO.Directory]::CreateDirectory($to)
            if($state){Move-SptLibraryUnit $source $target $state ($request.op -eq 'Disable') $Policy}
            elseif($dir){[IO.Directory]::Move($source,$target)}
            else{[Ecc.ModStageIO]::MoveOriginal($source,$target)}
            $message="$($request.op)d $folder."
        }
        default {Refuse 'Unknown SPT mod operation.'}
    }
    $installed=@(foreach($scope in 'Server','Client','Headless'){
        if(!$sets[$scope]){continue}
        foreach($base in $sets[$scope].Active,$sets[$scope].Disabled,$sets[$scope].Legacy){
            if(![IO.Directory]::Exists($base)){continue}
            foreach($item in [IO.DirectoryInfo]::new($base).EnumerateFileSystemInfos()){
                $dir=$item -is [IO.DirectoryInfo]
                if(($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -or
                   (!$dir -and ($scope -eq 'Server' -or $item.Extension -ne '.dll'))){continue}
                if($base -eq $sets[$scope].Disabled -and [IO.Path]::GetPathRoot($base) -ne [IO.Path]::GetPathRoot($Policy.EccRoot)){
                    # The Owner may have added unrelated files. Only inspect
                    # payloads for which this ECC root recorded a disable.
                    $root=if($scope -eq 'Server'){$roots.ServerRoot}else{$roots.ClientRoot}
                    $kind=if($scope -eq 'Server'){'SptServer'}else{'SptClient'}
                    $state=Get-EccSptToggleState $Policy.EccRoot $root $kind $item.Name $base
                    if(!$state -or ![IO.File]::Exists($state)){continue}
                }
                $warning=''
                $metadata=Get-SptUnitMetadata $item
                if($metadata.protected){$warning='Protected SPT or Fika component.'}
                elseif($metadata.partial){$warning='Incomplete inspection. Review the files manually.'}
                elseif($scope -ne 'Server' -and $dir -and ($metadata.components.Count -ne 1 -or $metadata.components[0].file -match '[\\/]')){
                    $warning='Review this plugin folder manually. It may contain shared files.'
                }
                $metadata + @{folder=$item.Name;enabled=($base -eq $sets[$scope].Active);scope=$scope
                    target=$item.FullName;warning=$warning;canToggle=(!$warning)}
            }
        }
    })
    if($roots.ClientRole -eq 'Headless'){
        $manager=Local "$($roots.ClientRoot)\FikaHeadlessManager.exe"
        if([IO.File]::Exists($manager)){
            $installed+=@( (Get-SptUnitMetadata ([IO.FileInfo]::new($manager))) + @{
                scope='Headless';folder='FikaHeadlessManager.exe';target=$manager;enabled=$true;canToggle=$false
                warning='Protected Fika headless manager. Presence does not indicate a running process.'
            } )
        }
    }
    if($request.op -eq 'List' -and $request.reviewPage){
        $start=60*([int]$request.reviewPage-1)
        for($i=$start;$i -ge 0 -and $i -lt [math]::Min($installed.Count,$start+60);$i++){
            $unit=$installed[$i]
            if($unit.scope -eq 'Server' -and $unit.canToggle){
                $unit.reviewHash=Get-ReviewedModContent $unit.target
            }
        }
    }
    Set-SptReceiptLinks $installed $roots $Policy
    @{installed=$installed;message=$message;preview=$preview;serverTarget=$roots.ServerTarget
        clientTarget=$roots.ClientTarget;clientRole=$roots.ClientRole;serverVersion=$roots.ServerVersion}
}
function Test-SptPluginUnit($path,$directory){
    if(!$directory){return $path -match '\.dll$' -and [IO.File]::Exists($path)}
    # Never move a collection of unrelated plugins as one item.
    $plugins=0
    $visited=0
    $directories=[Collections.Generic.Stack[IO.DirectoryInfo]]::new()
    $directories.Push([IO.DirectoryInfo]::new($path))
    try{
        while($directories.Count){
            foreach($item in $directories.Pop().EnumerateFileSystemInfos()){
                if(++$visited -gt 10000 -or ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)){return $false}
                if($item -is [IO.DirectoryInfo]){$directories.Push($item);continue}
                if($item.Extension -eq '.dll'){
                    if($item.DirectoryName -ne $path -or (Test-SptProtected $item.Name) -or ++$plugins -gt 1){return $false}
                }
            }
        }
    }catch{return $false}
    return $plugins -eq 1
}
