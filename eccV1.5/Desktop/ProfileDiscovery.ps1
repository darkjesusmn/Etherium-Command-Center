# Worker-only, read-only discovery. Never run a launcher, open a connection,
# return file contents or search recursively. Only return local, verified paths.
function Find-DesktopProfileResources($Profile){
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $failed=$false
    $result=@{java='';javaOnPath=$false;executable='';config='';ConfigRoot='';ServerLogRoot='';ServerLogPath=''}
    try{
        $game=[string]$Profile.KnownGame
        $base=LocalPath ([Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath))
        # Match the directory exclusions in Web/detect.js, including imported absolute roots.
        $inactive='(?:^|[\\/])(?:backups?|archives?|archived|old|\.bak)(?:[ _.-][^\\/]*)?(?:[\\/]|$)'
        if($base.Length -le 3 -or $base -match $inactive -or ![IO.Directory]::Exists($base)){return $result}
        function Resolve-DiscoveryPath([string]$folder,[string]$leaf='', [switch]$Directory){
            if(!$folder -or $folder -notmatch '^[a-z]:[\\/]' -or $leaf -match '(^|[\\/])\.\.([\\/]|$)|[:*?"<>|]' -or [IO.Path]::IsPathRooted($leaf)){return}
            try{
                # Optional PATH entries can include junctions or unsupported drives.
                $candidate=LocalPath ([IO.Path]::Combine($folder,$leaf)) -DiscoveryCandidate
                if(!$candidate){return}
                if($Directory){
                    if($candidate.Length -gt 3 -and [IO.Directory]::Exists($candidate)){return $candidate}
                }elseif([IO.File]::Exists($candidate)){return $candidate}
            }catch{} # Unsupported drives and junctions are never suggestions.
        }
        $template=if($manager -is [Management.Automation.PSModuleInfo]){
            & $manager {param($key) $script:KnownGames[$key]} $game
        }
        $hints=@($template.ExeHints)
        $archives=$null
        # The profile worker normally supplies the game catalog. Tests and
        # imported profiles may only have the server directory and game key.
        $fallback=@{
            Minecraft='server.jar','run.bat','start.bat';Hytale='HytaleServer.jar','Server\HytaleServer.jar','start.bat'
            Palworld='PalServer.exe';ProjectZomboid='StartServer64.bat';Valheim='valheim_server.exe','start_headless_server.bat'
            '7DaysToDie'='7DaysToDieServer.exe','startdedicated.bat';SPT='SPT_Runtime\SPT.Server.exe','SPT.Server.exe'
            Satisfactory='FactoryServer.exe'
        }
        foreach($hint in (($hints+@($fallback[$game]))|Select-Object -First 32)){
            if(!$hint -or $hint -eq 'java.exe' -or $hint -notmatch '\.(bat|exe|jar|lnk)$' -or $hint -match '^\.ecc-'){continue}
            if($game -eq 'Minecraft' -and $hint.Contains('*')){
                if($null -eq $archives){
                    try{
                        $archives=@([IO.Directory]::EnumerateFiles($base)|Select-Object -First 256|ForEach-Object {
                            [IO.Path]::GetFileName($_)
                        }|Where-Object {$_ -match '^[\w.+ -]+\.jar$' -and $_ -notmatch '-(installer|sources|javadoc)\.jar$'})
                    }catch{$archives=@()}
                }
                $matchesForHint=@($archives|Where-Object {$_ -like $hint})
                if($matchesForHint.Count -ne 1){continue}
                $hint=$matchesForHint[0]
            }
            if([IO.Path]::GetDirectoryName($hint) -notmatch $inactive -and (Resolve-DiscoveryPath $base $hint)){$result.executable=$hint;break}
        }
        if($game -in 'Minecraft','Hytale' -or $Profile.Executable -match '(^java(\.exe)?$|\.jar$)'){
            foreach($entry in ([string]$env:PATH -split ';'|Select-Object -First 128)){
                $candidate=Resolve-DiscoveryPath ([Environment]::ExpandEnvironmentVariables($entry.Trim().Trim('"'))) 'java.exe'
                if($candidate){$result.java=$candidate;$result.javaOnPath=$true;break}
            }
            if(!$result.java){
                foreach($leaf in 'jre\bin\java.exe','jdk\bin\java.exe','runtime\bin\java.exe','java\bin\java.exe','java.exe'){
                    $candidate=Resolve-DiscoveryPath $base $leaf
                    if($candidate){$result.java=$candidate;break}
                }
                if(!$result.java -and $env:JAVA_HOME){
                    $candidate=Resolve-DiscoveryPath $env:JAVA_HOME.Trim('"') 'bin\java.exe'
                    if($candidate){$result.java=$candidate}
                }
                if(!$result.java -and $env:ProgramFiles){
                    foreach($vendor in 'Java','Eclipse Adoptium','Microsoft','Zulu'){
                        $root=Resolve-DiscoveryPath $env:ProgramFiles $vendor -Directory
                        if(!$root){continue}
                        try{
                            foreach($dir in ([IO.Directory]::EnumerateDirectories($root)|Select-Object -First 24)){
                                if([IO.Path]::GetFileName($dir) -notmatch '^(jdk|jre|zulu|temurin|openjdk)'){continue}
                                $candidate=Resolve-DiscoveryPath $dir 'bin\java.exe'
                                if($candidate){$result.java=$candidate;break}
                            }
                        }catch{}
                        if($result.java){break}
                    }
                }
            }
        }
        $roots=@($Profile.ConfigRoot)+@($Profile.ConfigRoots|Select-Object -First 8)
        $logs=@($Profile.ServerLogRoot)
        $files=@()
        $patterns=@()
        switch($game){
            Minecraft {$files='server.properties';$logs+='logs';$patterns='latest.log'}
            Hytale {$files='config.json';$roots+='Server';$logs+='logs','Server\logs';$patterns='*_server.log'}
            {$_ -in '7DaysToDie','ProjectZomboid'} {
                # Never suggest an alternate copy after a missing or conflicting selection.
                $roots=@()
                if($game -eq '7DaysToDie'){$patterns='output_log_dedi__*.txt'}
                else{$logs+='%USERPROFILE%\Zomboid\Logs'}
                try{
                    . "$PSScriptRoot\Credentials.ps1"
                    $candidate=Resolve-CredentialConfig $Profile $game
                    if([IO.File]::Exists($candidate)){
                        $result.config=$candidate
                        $result.ConfigRoot=[IO.Path]::GetDirectoryName($candidate)
                    }
                }catch{} # Verify reports the failure. Other discovery is still useful.
            }
            Palworld {
                $files='PalWorldSettings.ini'
                $roots=@('Pal\Saved\Config\WindowsServer','Saved\Config\WindowsServer')+$roots
                $logs+='Pal\Saved\Logs','Saved\Logs';$patterns='Pal*.log'
            }
            Satisfactory {
                $files='Game.ini','GameUserSettings.ini','Engine.ini'
                $roots+='%LOCALAPPDATA%\FactoryGame\Saved\Config\Windows','%LOCALAPPDATA%\FactoryGame\Saved\Config\WindowsServer','FactoryGame\Saved\Config\WindowsServer'
                $logs+='FactoryGame\Saved\Logs';$patterns='FactoryGame.log'
            }
            SPT {
                $files='http.json','fika.json';$roots+='SPT_Runtime\SPT_Data\configs','SPT_Data\configs','SPT_Runtime\Aki_Data\configs','Aki_Data\configs'
                $logs+='SPT_Runtime\user\logs\spt','user\logs\spt'
            }
            Valheim {
                $roots+='%USERPROFILE%\AppData\LocalLow\IronGate\Valheim'
                $files='adminlist.txt','permittedlist.txt'
                $logs+='%USERPROFILE%\AppData\LocalLow\IronGate\Valheim'
                $patterns='valheim_server.log','valheim_output.log'
            }
        }
        foreach($item in ($roots+@($base))){
            if(!$item){continue}
            $root=Resolve-DiscoveryPath ([IO.Path]::Combine($base,[Environment]::ExpandEnvironmentVariables($item))) -Directory
            if(!$root -or $root -match $inactive){continue}
            foreach($file in $files){
                $candidate=Resolve-DiscoveryPath $root $file
                if($candidate){$result.config=$candidate;$result.ConfigRoot=$root;break}
            }
            if($result.config){break}
        }
        if($game -in 'Valheim','7DaysToDie'){$logs+=$base}
        foreach($item in $logs){
            if(!$item){continue}
            $root=Resolve-DiscoveryPath ([IO.Path]::Combine($base,[Environment]::ExpandEnvironmentVariables($item))) -Directory
            if(!$root -or $root -match $inactive){continue}
            if(!$result.ServerLogRoot){$result.ServerLogRoot=$root}
            foreach($pattern in $patterns){
                if($pattern.Contains('*')){
                    try{
                        $candidate=[IO.Directory]::EnumerateFiles($root)|Select-Object -First 256|Where-Object {
                            [IO.Path]::GetFileName($_) -like $pattern -and (Resolve-DiscoveryPath $root ([IO.Path]::GetFileName($_)))
                        }|Sort-Object {[IO.File]::GetLastWriteTimeUtc($_)} -Descending|Select-Object -First 1
                    }catch{$candidate=$null}
                }else{$candidate=Resolve-DiscoveryPath $root $pattern}
                if($candidate){$result.ServerLogPath=$candidate;$result.ServerLogRoot=$root;break}
            }
            if($result.ServerLogPath){break}
        }
        return $result
    }catch{$failed=$_;return $result}
    finally{if($script:eccWork){Complete-EccSpan 'Find-DesktopProfileResources' $clock $failed}}
}
