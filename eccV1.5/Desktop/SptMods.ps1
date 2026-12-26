# Dot-sourced by GameToolsBridge. Local checks every existing path component.
function Assert-SptName([string]$name){
    if(!$name -or $name -match '[\\/:*?"<>|\x00-\x1f~]|[. ]\z|\A(?:CON|PRN|AUX|NUL|COM[0-9¹²³]|LPT[0-9¹²³]) *(?:\.|\z)'){
        Refuse 'Invalid SPT mod path.'
    }
    $null=Resolve-EccModRelativePath $name
}
function Assert-SptTree([string]$path){
    foreach($item in [IO.DirectoryInfo]::new($path).EnumerateFileSystemInfos()){
        if($item.Attributes -band [IO.FileAttributes]::ReparsePoint){Refuse 'Mod folders cannot contain links or junctions.'}
        if($item -is [IO.DirectoryInfo]){Assert-SptTree $item.FullName}
    }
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
    $name -match '^(?:spt|spt_runtime|aki|bepinex|user|core|patchers|config|plugins)$|^(?:spt-core|spt-prepatch|fika)(?:$|[._-])'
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
        $top=$relative.Split('\')[0]
        if((Test-SptProtected $top) -or $relative -match '\.(?:exe|cmd|bat|ps1|vbs|msi|scr)$'){
            Refuse 'This package includes protected components or a separate installer. Follow the publisher instructions.'
        }
        if(!$parts[$kind]){
            $root=if($kind -eq 'Server'){$roots.ServerRoot}else{$roots.ClientRoot}
            if(!$root){Refuse 'This release requires the matching SPT game client with EscapeFromTarkov.exe and BepInEx/plugins/spt/spt-core.dll.'}
            $target=Get-EccModTarget $policy.EccRoot $root "Spt$kind"
            $disabled=if($kind -eq 'Server'){"$root\user\ECC-disabled-mods"}else{"$root\BepInEx\ECC-disabled-plugins"}
            foreach($candidate in "$target\$top","$disabled\$top"){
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
    $location="$base\Requirements\Downloads\ModStaging\$([guid]::NewGuid().ToString('N'))"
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
        $bytes=Read-EccModBytes "$store\$($entry.Id)\receipt.json" 16MB
        $sha=[Security.Cryptography.SHA256]::Create()
        try{$digest=[BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-','')}finally{$sha.Dispose()}
        if($digest -ne $entry.ReceiptHash){Refuse 'The dependency receipt changed. Review Downloads before continuing.'}
        $record=ConvertFrom-Json -InputObject ([Text.Encoding]::UTF8.GetString($bytes))
        foreach($file in $record.Files){
            if($file.Path.Split('\')[0] -eq $folder){Refuse 'Another installed mod requires this project. Restore dependent changes in Downloads before disabling it.'}
        }
    }
}
function Invoke-SptMods($request,$profile,$cacheRoot,$Policy){
    $roots=Get-EccSptRoots $profile
    $sets=@{Server=@{Active=$roots.ServerTarget;Disabled=(Local "$($roots.ServerRoot)\user\ECC-disabled-mods")}}
    if($roots.ClientRoot){
        $sets[$roots.ClientRole]=@{Active=$roots.ClientTarget;Disabled=(Local "$($roots.ClientRoot)\BepInEx\ECC-disabled-plugins")}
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
            if($request.op -eq 'Enable'){$from,$to=$to,$from}
            $source=Local "$from\$folder"
            $target=Local "$to\$folder"
            if([IO.Directory]::Exists($target) -or [IO.File]::Exists($target)){Refuse 'Destination already exists.'}
            $dir=[IO.Directory]::Exists($source)
            if($dir){Assert-SptTree $source}
            if($scope -eq 'Server'){
                if(!$dir){Refuse 'Mod folder unavailable. Refresh the list.'}
            }elseif(!(Test-SptPluginUnit $source $dir)){Refuse 'Select one plugin DLL or a dedicated single-plugin folder.'}
            Assert-EccModLease $Policy.CanApply
            if($request.op -eq 'Disable'){Assert-SptCanDisable $roots $policy $scope $folder}
            Assert-EccSptStopped $roots
            [void][IO.Directory]::CreateDirectory($to)
            if($dir){[IO.Directory]::Move($source,$target)}else{[IO.File]::Move($source,$target)}
            $message="$($request.op)d $folder."
        }
        default {Refuse 'Unknown SPT mod operation.'}
    }
    $installed=@(foreach($scope in 'Server','Client','Headless'){
        if(!$sets[$scope]){continue}
        foreach($base in $sets[$scope].Active,$sets[$scope].Disabled){
            if(![IO.Directory]::Exists($base)){continue}
            foreach($item in [IO.DirectoryInfo]::new($base).EnumerateFileSystemInfos()){
                $dir=$item -is [IO.DirectoryInfo]
                if(($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -or
                   (!$dir -and ($scope -eq 'Server' -or $item.Extension -ne '.dll'))){continue}
                $warning=''
                if(Test-SptProtected $item.Name){$warning='Protected SPT or Fika component.'}
                elseif($scope -ne 'Server' -and !(Test-SptPluginUnit $item.FullName $dir)){
                    $warning='Review this plugin folder manually. It may contain shared files.'
                }
                @{folder=$item.Name;enabled=($base -eq $sets[$scope].Active);scope=$scope
                    target=$item.FullName;warning=$warning;canToggle=(!$warning)}
            }
        }
    })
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
