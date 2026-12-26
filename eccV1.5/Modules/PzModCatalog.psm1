$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
if (-not ('Ecc.Diagnostics' -as [type])) { Import-Module (Join-Path $PSScriptRoot 'Diagnostics.psm1') }
# Script-defined PZ mod entries only. Never execute mod Lua or modify server files.
function New-EccPzSpawnCommand {
    param([ValidateSet('Item','Vehicle')][string]$Kind,[string]$FullType,[string]$Player,[int]$Count=1)
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan1 = [Ecc.Diagnostics]::Begin('function:New-EccPzSpawnCommand', 'PzModCatalog.psm1:6', $null)
        try {
        if ($FullType -notmatch '^[A-Za-z0-9_.-]+$') { throw 'Invalid spawn ID.' }
    if ([string]::IsNullOrWhiteSpace($Player)) { $Player='<user>' }
    if ($Player -match '["\r\n]') { throw 'Player names containing quotes or newlines cannot be inserted into a spawn command.' }
    if ($Kind -eq 'Vehicle') { return $( $__eccDiagResult1 = "/addvehicle ""$FullType"" ""$Player"""; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan1, $__eccDiagResult1); $__eccDiagResult1 ) }
    return $( $__eccDiagResult1 = "/additem ""$Player"" ""$FullType"" $([Math]::Max(1,$Count))"; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan1, $__eccDiagResult1); $__eccDiagResult1 )

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan1, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan1) }
    }

function Get-EccPzServerIniCandidates {
    param([hashtable]$Profile)
    $roots=@($Profile.ConfigRoot)+@($Profile.ConfigRoots)
    if (-not @($roots|Where-Object {$_}).Count) { $roots=@((Join-Path $env:USERPROFILE 'Zomboid\Server')) }
    $files=@(foreach($root in $roots|Where-Object {$_}|Select-Object -Unique){
        $root=[Environment]::ExpandEnvironmentVariables([string]$root)
        if(Test-Path -LiteralPath $root -PathType Container){Get-ChildItem -LiteralPath $root -File -Filter '*.ini'}
    })
    $name=[string]$Profile.ServerName
    if([string]$Profile.LaunchArgs -match '(?i)-servername\s+(?:"([^"]+)"|(\S+))'){$name=if($Matches[1]){$Matches[1]}else{$Matches[2]}}
    if($name){$files=@($files|Where-Object BaseName -eq $name)}
    return @($files|Sort-Object FullName -Unique|Select-Object -ExpandProperty FullName)
}

function _PzKeyValues([string]$Path) {
    $values=@{}
    foreach($line in Get-Content -LiteralPath $Path -ErrorAction Stop){
        if($line -match '^\s*([^#;=]+?)\s*=\s*(.*?)\s*$'){$values[$Matches[1].Trim()]=$Matches[2]}
    }
    return $values
}

function _PzModRoots([hashtable]$Profile,[string]$IniPath,[string]$ExtraRoot) {
    $roots=[Collections.Generic.List[string]]::new()
    $gameRoot=[Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath)
    if($gameRoot){
        $roots.Add([IO.Path]::Combine($gameRoot,'steamapps\workshop\content\108600'))
        $roots.Add([IO.Path]::Combine($gameRoot,'mods'))
        $parent=[IO.Directory]::GetParent($gameRoot)
        for($i=0;$i -lt 4 -and $parent;$i++){
            if($parent.Name -eq 'steamapps'){$roots.Add([IO.Path]::Combine($parent.FullName,'workshop\content\108600'));break}
            $parent=$parent.Parent
        }
    }
    $iniParent=Split-Path -Parent $IniPath
    if((Split-Path -Leaf $iniParent) -eq 'Server'){$roots.Add([IO.Path]::Combine((Split-Path -Parent $iniParent),'mods'))}
    if($ExtraRoot){$roots.Add([Environment]::ExpandEnvironmentVariables($ExtraRoot))}
    return @($roots|Select-Object -Unique|Where-Object {Test-Path -LiteralPath $_ -PathType Container})
}

function _PzVersion([string]$Text) {
    # System.Version orders an omitted revision below zero. Pad both bounds and builds.
    $parts=@($Text.Split('.'))
    while($parts.Count -lt 4){$parts+='0'}
    return [version]($parts -join '.')
}

function Read-EccPzScriptEntries {
    param([string]$Path,[string]$ModId,[string]$ModName)
    # Tokenize comments and strings before balancing braces (recipes/vehicle parts nest).
    $text=Get-Content -LiteralPath $Path -Raw -ErrorAction Stop
    $tokens=@([regex]::Matches($text,'(?s)//[^\r\n]*|/\*.*?\*/|"(?:\\.|[^"\\])*"|''(?:\\.|[^''\\])*''|[A-Za-z0-9_.+-]+|[{}=,;]')|Where-Object {$_.Value -notmatch '^//|^/\*'}|ForEach-Object Value)
    $module='Base';$depth=0;$moduleDepth=-1
    for($i=0;$i -lt $tokens.Count;$i++){
        $token=$tokens[$i]
        if($token -eq 'module' -and $i+2 -lt $tokens.Count -and $tokens[$i+2] -eq '{'){$module=$tokens[$i+1];$i+=2;$depth++;$moduleDepth=$depth;continue}
        if($token -eq '{'){$depth++;continue}
        if($token -eq '}'){$depth--;if($depth -lt $moduleDepth){$module='Base';$moduleDepth=-1};if($depth -lt 0){throw 'Unbalanced script braces.'};continue}
        if($depth -ne $moduleDepth -or $token -notin @('item','vehicle') -or ($i -gt 0 -and $tokens[$i-1] -eq 'template') -or $i+2 -ge $tokens.Count -or $tokens[$i+2] -ne '{'){continue}
        $kind=if($token -eq 'vehicle'){'Vehicle'}else{'Item'}
        $id=$tokens[$i+1];$i+=3;$inner=1;$props=@{}
        for(;$i -lt $tokens.Count;$i++){
            if($tokens[$i] -eq '{'){$inner++;continue}
            if($tokens[$i] -eq '}'){$inner--;if($inner -eq 0){break};continue}
            if($inner -eq 1 -and $i+1 -lt $tokens.Count -and $tokens[$i+1] -eq '='){
                $key=$tokens[$i];$i+=2;$value=[Collections.Generic.List[string]]::new()
                for(;$i -lt $tokens.Count -and $tokens[$i] -notin @(',',';','{','}');$i++){$value.Add($tokens[$i])}
                $props[$key]=($value -join ' ').Trim('"').Trim("'")
                $i--
            }
        }
        if($inner -ne 0){throw "Unclosed $kind definition: $id"}
        $display=if($props.DisplayName){$props.DisplayName}else{$id}
        [pscustomobject]@{Kind=$kind;FullType="$module.$id";DisplayName=$display;DisplayCategory=[string]$props.DisplayCategory;ModId=$ModId;ModName=$ModName;SourceFile=$Path;Excluded=($props.OBSOLETE -match '^(true|yes|1)$' -or $props.Hidden -match '^(true|yes|1)$');Conflicts='';ListText="$display [$module.$id] - $ModName"}
    }
    if($depth -ne 0){throw 'Unbalanced script braces.'}
}

function Get-EccPzModCatalog {
    param([hashtable]$Profile,[string]$IniPath,[string]$ExtraRoot='', [string]$BuildVersion='42.0',[System.Collections.IDictionary]$ProgressState,$OperationContext)
    $trace={param($event,$count=0)try{if($OperationContext -and $OperationContext.PSObject.Methods['TraceDecision']){$OperationContext.TraceDecision($event,[long]$count)}}catch{}}
    $debugCounts=@{MetadataErrors=0;Unmatched=0;VersionRejected=0;ScriptErrors=0;Conflicts=0}
    & $trace 'mod-scan-start'
    # ECC-DIAGNOSTIC-SPAN
        $__eccDiagSpan2 = [Ecc.Diagnostics]::Begin('function:Get-EccPzModCatalog', 'PzModCatalog.psm1:96', $null)
        try {
        $ErrorActionPreference='Stop'
    # Publish a single immutable snapshot; the UI polls it without touching worker controls.
    $report={param($message,$path,$percent=-1)
        if($OperationContext){$OperationContext.ThrowIfCancellationRequested();if($percent -ge 0){$OperationContext.Report($message,$percent,100)}else{$OperationContext.Report($message)}}
        if($null -ne $ProgressState){$ProgressState['Snapshot']=[pscustomobject]@{Message=$message;Path=$path;Percent=$percent}}
    }
    $enumerate={param($root,$filter,$phase)
        $pending=[Collections.Generic.Stack[string]]::new();$pending.Push($root)
        while($pending.Count){
            $directory=$pending.Pop();& $report $phase $directory
            Get-ChildItem -LiteralPath $directory -File -Filter $filter
            foreach($child in Get-ChildItem -LiteralPath $directory -Directory){
                if(-not ($child.Attributes -band [IO.FileAttributes]::ReparsePoint)){$pending.Push($child.FullName)}
            }
        }
    }
    & $report 'Reading enabled server mods...' $IniPath
    $build=_PzVersion $BuildVersion
    $majorOnly=$BuildVersion -match '^\d+$'
    if(-not(Test-Path -LiteralPath $IniPath -PathType Leaf)){throw 'Select the server INI that enables these mods.'}
    $settings=_PzKeyValues $IniPath
    $enabled=@(([string]$settings.Mods -split ';')|ForEach-Object {$_.Trim().TrimStart('\')}|Where-Object {$_}|Select-Object -Unique)
    & $trace 'mod-enabled-count' $enabled.Count
    $workshop=@(([string]$settings.WorkshopItems -split ';')|ForEach-Object {$_.Trim()}|Where-Object {$_ -match '^\d+$'}|Select-Object -Unique)
    $warnings=[Collections.Generic.List[string]]::new();$missing=[Collections.Generic.List[string]]::new();$index=@{}
    $roots=@(_PzModRoots $Profile $IniPath $ExtraRoot)
    & $trace 'mod-roots-ready' $roots.Count
    if($majorOnly){$warnings.Add("Broad Build $BuildVersion scan: newest installed branch per enabled mod is shown. Enter the full server version to check exact compatibility.")}
    if(-not $roots.Count){$warnings.Add('No server mod folders found. Check the profile server path or use Server Mods... to select the server mod storage.')}
    $metadataCount=0
    foreach($root in $roots){
        # Workshop IDs are package locations; mod.info IDs decide what is enabled.
        $scanRoots=if((Split-Path -Leaf $root) -eq '108600' -and $workshop.Count){@($workshop|ForEach-Object {[IO.Path]::Combine($root,$_)}|Where-Object {Test-Path -LiteralPath $_})}else{@($root)}
        foreach($scanRoot in $scanRoots){
            foreach($info in & $enumerate $scanRoot 'mod.info' 'Locating server mods (file total not known yet)...'){
                try{
                    $metadataCount++;& $report "Checking mod metadata: $metadataCount files; $($index.Count)/$($enabled.Count) enabled mods located" $info.FullName
                    $metadata=_PzKeyValues $info.FullName;$id=[string]$metadata.id
                    if(-not $id -or $id -notin $enabled){$debugCounts.Unmatched++;continue}
                    if($metadata.versionMin){$min=_PzVersion $metadata.versionMin;if(($majorOnly -and $build.Major -lt $min.Major) -or (-not $majorOnly -and $build -lt $min)){$debugCounts.VersionRejected++;continue}}
                    if($metadata.versionMax){$max=_PzVersion $metadata.versionMax;if(($majorOnly -and $build.Major -gt $max.Major) -or (-not $majorOnly -and $build -gt $max)){$debugCounts.VersionRejected++;continue}}
                    $directory=$info.Directory.FullName;$leaf=$info.Directory.Name;$version=[version]'0.0'
                    if($leaf -match '^\d+(?:\.\d+)*$'){$version=_PzVersion $leaf;$base=$info.Directory.Parent.FullName}
                    elseif($leaf -eq 'common'){$version=[version]'0.1';$base=$info.Directory.Parent.FullName}
                    else{
                        $base=$directory
                        if($build.Major -ge 42 -and @(Get-ChildItem -LiteralPath $base -Directory|Where-Object Name -match '^\d+(?:\.\d+)*$').Count){$debugCounts.VersionRejected++;continue}
                    }
                    if($version.Major -gt 0 -and ($version.Major -ne $build.Major -or (-not $majorOnly -and $version -gt $build))){$debugCounts.VersionRejected++;continue}
                    $record=[pscustomobject]@{Id=$id;Name=if($metadata.name){$metadata.name}else{$id};Directory=$directory;Base=$base;Version=$version;Require=[string]$metadata.require}
                    if(-not $index.ContainsKey($id)){$index[$id]=$record}
                    elseif($index[$id].Base -eq $base -and $version -gt $index[$id].Version){$index[$id]=$record}
                    elseif($index[$id].Base -ne $base){$warnings.Add("Multiple installed copies of mod '$id'; using $($index[$id].Base).")}
                }catch [OperationCanceledException]{throw}catch{$debugCounts.MetadataErrors++;$warnings.Add("Cannot read $($info.FullName): $($_.Exception.Message)")}
            }
        }
    }
    & $trace 'mod-metadata-checked' $metadataCount
    & $trace 'mod-metadata-errors' $debugCounts.MetadataErrors
    & $trace 'mod-enabled-unmatched' $debugCounts.Unmatched
    & $trace 'mod-version-rejected' $debugCounts.VersionRejected
    $entries=@{};$found=0;$scanned=0;$jobs=[Collections.Generic.List[object]]::new()
    foreach($id in $enabled){
        if(-not $index.ContainsKey($id)){$missing.Add($id);continue}
        $mod=$index[$id];$found++
        foreach($dependency in ($mod.Require -split '[,;]')){$dependency=$dependency.Trim().TrimStart('\');if($dependency -and $dependency -notin $enabled){$warnings.Add("$id requires '$dependency', which is not listed in enabled Mods.")}}
        $scriptFiles=@{}
        $layers=if($mod.Version -gt [version]'0.0'){@([IO.Path]::Combine($mod.Base,'common'),$mod.Directory)|Select-Object -Unique}else{@($mod.Directory)}
        foreach($layer in $layers){
            $scripts=[IO.Path]::Combine($layer,'media\scripts')
            if(-not(Test-Path -LiteralPath $scripts)){continue}
            foreach($file in & $enumerate $scripts '*.txt' "Finding scripts for $id ($found/$($enabled.Count) enabled mods)..."){$scriptFiles[$file.FullName.Substring($scripts.Length).TrimStart('\')]=$file.FullName}
        }
        foreach($relative in @($scriptFiles.Keys|Sort-Object)){
            $jobs.Add([pscustomobject]@{Path=$scriptFiles[$relative];Id=$id;Name=$mod.Name;Relative=$relative})
        }
    }
    & $trace 'mod-scripts-planned' $jobs.Count
    $processed=0
    foreach($job in $jobs){
            & $report "Reading scripts: $processed/$($jobs.Count) complete; mod $($job.Id)" $job.Path ([int](100*$processed/[Math]::Max(1,$jobs.Count)))
            try{
                $read=@(Read-EccPzScriptEntries -Path $job.Path -ModId $job.Id -ModName $job.Name);$scanned++
                foreach($entry in $read){
                    $key=$entry.Kind+'|'+$entry.FullType
                    if($entries.ContainsKey($key)){$debugCounts.Conflicts++;$entry.Conflicts="Also defined by $($entries[$key].ModId); later enabled mod shown.";$warnings.Add("Duplicate $($entry.FullType): $($entry.Conflicts)")}
                    $entries[$key]=$entry
                }
            }catch [OperationCanceledException]{throw}catch{$debugCounts.ScriptErrors++;$warnings.Add("$($job.Id) / $($job.Relative) : $($_.Exception.Message)")}
            $processed++
    }
    & $report "Scan complete: $processed/$($jobs.Count) script files processed" '' 100
    & $trace 'mod-scripts-read' $scanned
    & $trace 'mod-script-errors' $debugCounts.ScriptErrors
    & $trace 'mod-definition-conflicts' $debugCounts.Conflicts
    & $trace 'mod-result-ready' @($entries.Values|Where-Object {-not $_.Excluded}).Count
    & $trace 'mod-warning-count' $warnings.Count
    return $( $__eccDiagResult2 = [pscustomobject]@{Entries=@($entries.Values|Where-Object {-not $_.Excluded}|Sort-Object Kind,DisplayName,FullType);Enabled=$enabled.Count;Found=$found;Missing=@($missing.ToArray());Warnings=@($warnings.ToArray()|Select-Object -Unique);Files=$scanned;IniPath=$IniPath;BuildVersion=$BuildVersion;Roots=$roots;BroadBuild=$majorOnly}; [Ecc.Diagnostics]::ResultObject($__eccDiagSpan2, $__eccDiagResult2); $__eccDiagResult2 )

        } catch {
            [Ecc.Diagnostics]::Error($__eccDiagSpan2, $_.Exception.GetType().FullName, $_.FullyQualifiedErrorId)
            if($OperationContext -and $OperationContext.IsCancellationRequested){& $trace 'mod-scan-cancelled'}else{& $trace 'mod-scan-failed'}
            throw
        } finally { [Ecc.Diagnostics]::End($__eccDiagSpan2) }
    }

Export-ModuleMember -Function Get-EccPzModCatalog, Get-EccPzServerIniCandidates, Read-EccPzScriptEntries, New-EccPzSpawnCommand

if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.PzModCatalog' $script:eccImportClock $false}
