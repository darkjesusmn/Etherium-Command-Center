# ProfileBridge and ServerBridge workers only. Never return script text, command
# arguments or raw I/O errors to the web view. Keep original launchers intact.
# For known server programs, remove vendor switches explicitly supplied by
# this profile. Never put profile argument values into a second BAT on disk.
function Merge-DesktopVendorOptions([string]$Command,[string]$Tail,[string]$Arguments,[switch]$GuardConflicts,[switch]$Valheim){
    if(!$Valheim -and (!$Tail.Trim() -or !$Arguments.Trim())){return $Command+$Tail}
    $keys=@{}
    $pass=$false
    $result=$Command
    foreach($source in @($Arguments,$Tail)){
        $seen=@{}
        $offset=0
        while($offset -lt $source.Length){
            if([char]::IsWhiteSpace($source[$offset])){$offset++;continue}
            # Tokenize simple switches with an optional single value. Reject
            # ambiguous positional, escaped-quote and multi-value syntaxes.
            $option=[regex]::Match($source.Substring($offset),'^(?<key>--?[\w.-]+|nogui)(?:(?:=|\s+(?![-\s]))(?:"[^"]*"|[^\s"]+))?(?=\s|$)')
            if(!$option.Success){throw 'Unsupported option syntax.'}
            $key=$option.Groups['key'].Value
            $value=$option.Value.Substring($key.Length).TrimStart(' ','=').Trim('"')
            if($Valheim){
                if($key -match '^--?(?:server-)?port$'){$key='-port'}
                if(($key -eq '-crossplay' -and $option.Value -ne $key) -or
                    ($key -in '-port','-password','-world','-name','-public' -and !$value) -or
                    ($key -eq '-port' -and ($value -notmatch '^\d{1,5}$' -or [int]$value -lt 1 -or [int]$value -gt 65534))){throw 'Review Valheim options.'}
            }
            if($seen.ContainsKey($key)){throw 'Duplicate option.'}
            $seen[$key]=$true
            if($pass){
                if(!$keys.ContainsKey($key)){$result+=' '+$option.Value}
                elseif($GuardConflicts -and $keys[$key] -cne $value){throw 'Conflicting launcher settings.'}
            }else{$keys[$key]=$value}
            $offset+=$option.Length
        }
        $pass=$true
    }
    return $result
}
function Test-DesktopSevenDefault($Data){
    # Exact Steam launcher with the GAMENAME branch, log pruning and app-ID
    # file write. Only reproduce its dedicated command, never its file edits.
    if($Data.Hash -eq 'FABE81FBD61EAFC0AA4FB5A517C834E376001874B7DADA45AC5F4FD8830F7AA9'){return $true}
    $body=@(($Data.Text -split '\r?\n') | ForEach-Object {$_.Trim()} |
        Where-Object {$_ -and $_ -notmatch '^@?(?:echo off|set Steam(?:App|Game)Id=251570|pause|cd /d "%~dp0")$'})
    return $body.Count -eq 1 -and $body[0] -match '^@?(?:start\s+(?:""\s+)?)?"?(?:\.\\)?7DaysToDieServer\.exe"?\s+-logfile "\$LOGFILE" -quit -batchmode -nographics -configfile=serverconfig\.xml %\* -dedicated$'
}
function Get-DesktopSevenArguments([string]$Arguments){
    $defaults=' -logfile "$LOGFILE" -quit -batchmode -nographics -configfile=serverconfig.xml'
    if($Arguments -match '[\x00-\x1f]|\\"|\\\\' -or $Arguments.Split('"').Length % 2 -eq 0){throw 'Review dedicated server options.'}
    $dedicated=$false
    $options=foreach($token in [regex]::Matches($Arguments,'(?:[^\s"]+|"[^"]*")+')){
        if($token.Value -eq '-dedicated'){
            if($dedicated){throw 'Repeated dedicated option.'}
            $dedicated=$true
        }elseif($token.Value -match '^-dedicated'){throw 'Review dedicated server options.'}
        else{$token.Value}
    }
    $options=$options -join ' '
    $line=((Merge-DesktopVendorOptions '' $defaults $options)+' '+$options).Trim()
    return $line+' -dedicated'
}

function New-DesktopBatchText($Profile,[string]$Text,[hashtable]$Dependencies=@{},[switch]$Original){
    if($Profile.KnownGame -eq 'Valheim' -and $Dependencies.vendorHash -eq '95F6B52B768C60BD55F370710632DE3D545AA1ACAA817238FE0F46C1642045B3'){
        # The Steam comments include shell metacharacters. Strip these lines
        # only for the byte-identified script. Parse its real server command.
        $Text=(($Text -split '\r?\n') | Where-Object {$_ -notmatch '^\s*@?(?:rem\b|::|echo\b)'}) -join [Environment]::NewLine
    }
    if($Profile.KnownGame -eq '7DaysToDie' -and (Test-DesktopSevenDefault @{Text=$Text;Hash=$Dependencies.vendorHash})){
        $Dependencies.sevenDefault=$true
        $Dependencies.native='7DaysToDieServer.exe'
        return "@echo off`r`nset SteamAppId=251570`r`nset SteamGameId=251570`r`n.\7DaysToDieServer.exe %*`r`n"
    }
    if($Profile.KnownGame -eq 'ProjectZomboid'){
        $saved=Get-EccProfileMemoryPlan $Profile
        if($saved.Error){throw $saved.Error}
    }
    $probe=$Profile.Clone()
    $probe.PzHeapOverrideEnabled=$true
    $memory=Get-EccProfileMemoryPlan $probe
    if($memory.Mode -eq 'PzBatch'){
        $converted=ConvertTo-EccPzHeapLauncher $probe $Text
        $Text=$converted.Text
        # The supported PZ command resolves its bundled JVM and classpath
        # relative to the vendor folder even without a cd /d prologue.
        $Dependencies.pzBatch=$true
        $pattern='^\s*"\.\\jre64\\bin\\java\.exe"\s+.*\s+zombie\.network\.GameServer(?:\s|$)'
    }else{
        # Collapse simple vendor option continuations before parsing. Never
        # evaluate the script, follow nested scripts or interpret branches.
        $Text=$Text -replace '[ \t]+\^\r?\n[ \t]*',' '
        $pattern='^\s*@?(?:(?:java(?:\.exe)?\s+)|(?:"[\w .\\-]+\.exe"|[\w.\\-]+\.exe)(?:\s+|$))'
    }
    $lines=[regex]::Split($Text,'(\r?\n)')
    $count=0
    for($i=0;$i -lt $lines.Count;$i+=2){
        $line=$lines[$i]
        if(!$line.Trim()){continue}
        if($memory.Mode -ne 'PzBatch'){
            if($line -match '^\s*@?(?:pause(?:\s*>\s*nul)?|echo(?:\.|\s+[^&|<>^%!]*)|::[^&|<>^%!]*)\s*$'){
                $lines[$i]=''
                continue
            }
            if($line -match '^\s*@?set\s+"?SteamAppId=(\d+)"?\s*$'){
                if($Dependencies.steam -or $line.Split('"').Length -eq 2){throw 'Ambiguous Steam ID.'}
                $Dependencies.steam=$Matches[1]
                continue
            }
            if($Profile.KnownGame -eq 'Valheim'){
                $line=$line -replace '^(\s*@?(?:\.\\)?valheim_server)(?=\s|$)','$1.exe'
            }
            # Keep the process in the foreground so ECC owns its lifetime.
            $line=$line -replace '^\s*@?start\s+(?:"[^"%&|<>^!]*"\s+)?(?:/(?:wait|b|normal|high|abovenormal)\s+)*(?=(?:\.\\)?(?:valheim_server|7DaysToDieServer|PalServer|FactoryServer)\.exe(?:\s|$))',''
        }
        if($line -notmatch $pattern){
            if($memory.Mode -ne 'PzBatch' -and $line -notmatch '^\s*@?(?:echo off|setlocal(?: enableextensions)?|cd /d "%~dp0"|pause|rem(?:\s+[^&|<>^%!]*)?)\s*$'){throw 'Unsupported wrapper.'}
            continue
        }
        $count++
        $forward=[regex]::Match($line,'\s+(?:%\*|%1(?:\s+%2)?)\s*$')
        if($Original -and $Profile.LaunchArgs -and $Profile.KnownGame -ne 'Valheim'){
            if(!$forward.Success -or ($forward.Value.Trim() -ne '%*' -and
                ($forward.Value.Trim() -notmatch '^%1\s+%2$' -or $Profile.LaunchArgs -notmatch '^\s*[\w.-]+\s+[\w.-]+\s*$'))){throw 'Review BAT argument forwarding.'}
        }
        if($forward.Success){$line=$line.Substring(0,$forward.Index)}
        $safe=if($memory.Mode -eq 'PzBatch'){$line.Replace('%PZ_CLASSPATH%','CLASSPATH')}else{$line}
        if($safe -match '[%&|<>^!()]' -or ($line.Split('"').Length % 2) -eq 0){throw 'Ambiguous invocation.'}
        if($memory.Mode -ne 'PzBatch' -and $line -match '^\s*@?java(?:\.exe)?\s+'){
            if($line -match '^\s*@?java(?:\.exe)?\s+@user_jvm_args\.txt\s+@(libraries[/\\][\w./\\-]+[/\\]win_args\.txt)\s*$'){
                $Dependencies.winArgs=$Matches[1]
                if($Profile.MinRamGB -or $Profile.MaxRamGB -or $Profile.LaunchArgs -match '@|-Xm[sx]' -or $line.Contains('..')){throw 'External JVM options conflict.'}
                $lines[$i]=$line.TrimEnd()+' %*'
                continue
            }
            if($line -notmatch '^(?<java>\s*@?java(?:\.exe)?)(?<options>(?:\s+(?:-Xm[sx]\d+[KMG]|-XX:AOTCache=[\w.\\/-]+|-XX:[+-]Use(?:G1|Z|Parallel)GC|-Dfile.encoding=UTF-8))*)\s+(?<jar>-jar\s+(?:"[\w .\\/-]+\.jar"|[\w.\\/-]+\.jar))(?<tail>(?:\s+.*)?)$'){throw 'Unsupported Java command.'}
            $tail=$Matches.tail
            $java=$Matches.java;$options=$Matches.options;$jar=$Matches.jar
            $probe.Executable='server.jar'
            $plan=Get-EccProfileMemoryPlan $probe
            if($plan.Error -or $tail -match '(?:^|\s)-Xm[sx]'){throw 'Conflicting Java options.'}
            $heap=@{}
            foreach($m in [regex]::Matches($options,'(?i)-Xm([sx])(\d+)([KMG])')){
                $key=$m.Groups[1].Value
                if($heap.ContainsKey($key)){throw 'Duplicate heap option.'}
                $heap[$key]=[long]$m.Groups[2].Value * @{K=1KB;M=1MB;G=1GB}[$m.Groups[3].Value]
            }
            foreach($m in [regex]::Matches($plan.JvmArguments,'-Xm([sx])(\d+)G')){
                $key=$m.Groups[1].Value
                $heap[$key]=[long]$m.Groups[2].Value * 1GB
                $options=$options -replace ("\s+-Xm"+$key+"\d+[KMG]"),''
                $options+=' '+$m.Value
            }
            if($heap.s -and $heap.x -and $heap.s -gt $heap.x){throw 'Conflicting heap bounds.'}
            $line=Merge-DesktopVendorOptions ($java+$options+' '+$jar) $tail $Profile.LaunchArgs
        }elseif($memory.Mode -ne 'PzBatch' -and ($Profile.MinRamGB -or $Profile.MaxRamGB)){
            throw 'Native wrapper does not support JVM heap options.'
        }elseif($memory.Mode -eq 'PzBatch' -and $line -match '^(?<command>.*\s+zombie\.network\.GameServer)(?<tail>(?:\s+.*)?)$'){
            $line=Merge-DesktopVendorOptions $Matches.command $Matches.tail $Profile.LaunchArgs
        }elseif($line -match '^(?<command>\s*@?"?(?:\.\\)?(?:valheim_server|7DaysToDieServer|PalServer|FactoryServer)\.exe"?)(?<tail>(?:\s+.*)?)$'){
            $command=$Matches.command;$tail=$Matches.tail
            $native=$command.Trim().TrimStart('@').Trim('"') -replace '^\.\\',''
            $target=@{Valheim='valheim_server.exe';'7DaysToDie'='7DaysToDieServer.exe';Palworld='PalServer.exe';Satisfactory='FactoryServer.exe'}
            if($Profile.KnownGame -and $native -ne $target[$Profile.KnownGame]){throw 'Check the selected server program.'}
            $Dependencies.native=$native
            if($native -eq 'valheim_server.exe' -and $Original -and $forward.Success -and $forward.Value.Trim() -ne '%*'){throw 'Review Valheim forwarding.'}
            if($native -eq 'valheim_server.exe' -and ($Original -or $tail -match '(?:^|\s)-password\b' -or !$forward.Success)){
                # Private vendor settings travel only in memory. Neither an
                # approved receipt nor an ECC-generated BAT contains them.
                $Dependencies.valheim=$tail
                $line='.\valheim_server.exe'
            }elseif(!$Original){
                $line=Merge-DesktopVendorOptions $command $tail $Profile.LaunchArgs
            }
        }elseif($memory.Mode -ne 'PzBatch'){
            throw 'Unsupported server invocation.'
        }
        if($line -match '(?i)(?:password|secret|token|apikey)'){throw 'Review private vendor arguments.'}
        # Keep credentials and user input out of the copy. ServerManager
        # supplies the current profile arguments at runtime through cmd.
        $lines[$i]=$line+' %*'
    }
    if($count -ne 1){throw 'Expected one server command.'}
    # Suppress cmd echo even if the supplier omitted it. Arguments can
    # contain private settings that should not appear in Live Logs.
    return "@echo off`r`n"+($lines -join '')
}

function Get-DesktopSpecialLauncherPlan([hashtable]$Profile,[string]$PortableRoot=$script:Root){
    # Internal only. EffectiveArguments can contain private server settings.
    # ServerManager resolves this again after progress callbacks, just before
    # starting the child. Never store a plan on a saved profile.
    $game=[string]$Profile.KnownGame
    $seven=$game -eq '7DaysToDie'
    $exe=[string]$Profile.Executable
    $bat=$exe -match '\.bat\z'
    $managed=$Profile.EccDesktop.launch -eq 'Managed copy'
    $line=[string]$Profile.LaunchArgs
    $errorText='Review the selected launcher and its arguments. Use a supported server BAT with one command or select the dedicated server program.'
    try{
        $folder=LocalPath ([Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath))
        $work=Get-EccJavaWorkingDirectory $Profile
        if($work.issue -or ($bat -and $work.path.TrimEnd('\') -ne $folder.TrimEnd('\'))){throw 'Working directory.'}
        $plan=@{WorkingDirectory=$work.path;LaunchArgs=$line;EffectiveArguments=$line}
        $details=@{}
        if($Profile.DesktopManagedBatch -and (!$managed -or $Profile.DesktopManagedBatch -cne $Profile.EccDesktop.managedLauncher.file)){throw 'Stale managed selection.'}
        if($bat){
            if($folder -match '[%&|<>^!]' -or $exe -match '^\.ecc-|[%&|<>^!]' -or
                $line -match '[\x00-\x1f&|<>^%!()]|\\\\' -or $line.Split('"').Length % 2 -eq 0){throw 'Unsafe BAT path or arguments.'}
            $plan.File=[Ecc.ConfigFiles]::PathFor($folder,$exe)
            $vendor=Read-DesktopVendorBatch $plan.File
            $plan.Hash=$details.vendorHash=$vendor.Hash
            if($managed){
                $receipt=Invoke-DesktopLauncher $Profile Inspect -PortableRoot $PortableRoot
                if($receipt.state -ne 'Ready' -or $Profile.EccDesktop.managedLauncher.vendorHash -cne $vendor.Hash){
                    $errorText='Review and reapply the managed BAT or restore the original before starting.'
                    throw 'Receipt.'
                }
                $plan.ManagedFile=$receipt.managedFile
                $plan.CopyHash=$Profile.EccDesktop.managedLauncher.copyHash
            }elseif($game -eq 'Minecraft' -and $exe -eq 'start.bat' -and
                [regex]::Matches($vendor.Text,'(?im)^[ \t]*@?set[ \t]+"?SCRIPTDIR=%~dp0"?[ \t]*\r?$').Count -eq 1 -and
                [regex]::Matches($vendor.Text,'(?im)^[ \t]*@?set[ \t]+"?PSSCRIPTPATH=%SCRIPTDIR%start\.ps1"?[ \t]*\r?$').Count -eq 1){
                foreach($leaf in 'start.ps1','variables.txt'){
                    $plan[$leaf]=([Ecc.ConfigFiles]::Read([Ecc.ConfigFiles]::PathFor($folder,$leaf),$null)).Hash
                }
                $plan.MinecraftWrapper=$true
                return $plan
            }
            $copy=New-DesktopBatchText $Profile $vendor.Text $details -Original:(!$managed)
            $copy=$copy -replace '(?im)^[ \t]*@?cd /d "%~dp0"[ \t]*(?=\r?$)','@rem ECC started in the original launcher directory'
            if(!$managed){$plan.Text=$copy}
            if($details.steam){$plan.SteamAppId=$details.steam}
            if($details.native){
                $native=[Ecc.ConfigFiles]::PathFor($folder,$details.native)
                if(!(Test-EccLocalEntry $native) -or ![IO.FileInfo]::new($native).Length){throw 'Missing server executable.'}
                $command=[regex]::Match($copy,'(?im)^[ \t]*@?"?(?:\.\\)?[\w.]+\.exe"?[ \t]+(.*?)%\*[ \t]*\r?$')
                if(!$command.Success){throw 'Missing invocation.'}
                $plan.EffectiveArguments=($command.Groups[1].Value+$line).Trim()
                if($details.ContainsKey('valheim')){
                    # The shipped profile template is inherited. Its placeholder
                    # password must never replace a server's own private value.
                    if($line -ceq '-nographics -batchmode -name "My Valheim Server" -port 2456 -world "Dedicated" -password "change-me" -public 1 -crossplay -saveinterval 900 -preset Normal -logFile "logs\valheim_output.log"'){$line=''}
                    if($line -match '(?:^|\s)-password(?:\s+|=)"?change-me"?(?:\s|$)'){throw 'Review the private password.'}
                    $guard=(!$managed -and !($Profile.EccDesktop.overrideArgs -is [bool] -and $Profile.EccDesktop.overrideArgs))
                    $errorText='Review Valheim settings in Launcher. Use a game port from 1 to 65534 and remove duplicate or conflicting switches. Save your overrides or apply a managed copy.'
                    $line=((Merge-DesktopVendorOptions '' $details.valheim $line -GuardConflicts:$guard -Valheim)+' '+$line).Trim()
                    $plan.LaunchArgs=$plan.EffectiveArguments=$line
                    if(!$managed){$plan.DirectFile=$native;$plan.Remove('Text')}
                }
            }elseif(!$details.sevenDefault){
                if($game -and $game -notin 'Minecraft','Hytale','Custom'){throw 'Unexpected Java command.'}
                $command=[regex]::Match($copy,'(?im)^[ \t]*@?java(?:\.exe)?[ \t]+(.*?)%\*[ \t]*\r?$')
                if(!$command.Success -or $details.steam){throw 'Review Java settings.'}
                $java=$Profile.Clone()
                $java.Executable='java.exe'
                $java.LaunchArgs=($command.Groups[1].Value+$line).Trim()
                if($details.winArgs){
                    foreach($leaf in $details.winArgs,'user_jvm_args.txt'){
                        $path=LocalPath ([IO.Path]::Combine($folder,$leaf))
                        $plan.ConfigHash+=([Ecc.ConfigFiles]::Read($path,$null)).Hash
                    }
                }
                $errorText='Review Java, the server JAR and its argument files. Select a valid local java.exe and run Verify again.'
                Assert-EccLaunchJava $java
                $plan.JavaArchive=(Get-EccLaunchJar $java).path
                $plan.DirectFile=$java.DesktopJavaPath
                $plan.LaunchArgs=$plan.EffectiveArguments=$java.LaunchArgs
                $plan.Remove('Text')
                $plan.Remove('ManagedFile')
            }
        }elseif($seven -and $exe -eq '7DaysToDieServer.exe' -and !$managed){
            $plan.DirectFile=[Ecc.ConfigFiles]::PathFor($folder,$exe)
            if(!(Test-EccLocalEntry $plan.DirectFile) -or ![IO.FileInfo]::new($plan.DirectFile).Length){throw 'Missing dedicated server.'}
        }else{throw 'Unsupported launcher.'}
        if($seven){
            $errorText='Review the 7 Days to Die dedicated server command, working directory, active XML, port and maximum players. Keep one matching config and verify again.'
            if(($Profile.SteamAppId -and $Profile.SteamAppId -ne '251570') -or ($details.steam -and $details.steam -ne '251570')){throw 'Steam ID.'}
            $plan.SteamAppId='251570'
            . "$PSScriptRoot\Credentials.ps1"
            function Fail([string]$message){Refuse $message}
            $effective=''
            $config=Resolve-CredentialConfig $Profile $game ([ref]$effective) $PortableRoot
            if(!$bat -or $details.sevenDefault){$plan.LaunchArgs=$effective}
            $plan.EffectiveArguments=$effective
            $settings=Get-EccSevenDaysLauncherPlan -Profile $Profile -Arguments $effective -ConfigPath $config
            $plan.ConfigHash=$settings.hash
            $plan.ConfigPath=$config
            $plan.Port=$settings.port
            $plan.Capacity=$settings.capacity
        }
        return $plan
    }catch{Refuse $errorText}
}

function Assert-DesktopSpecialLaunch([hashtable]$Profile){
    if($Profile.KnownGame -eq 'ProjectZomboid'){return}
    if($Profile.KnownGame -eq 'Valheim'){
        $reason='Valheim needs the game port and the following port. Choose a game port from 1 to 65534 and check the launcher.'
        if($Profile.EccDesktop.port -and [int]$Profile.EccDesktop.port -gt 65534){Refuse $reason}
        if($Profile.Executable -notmatch '\.bat\z'){
            $tokens=[Ecc.LaunchTokens]::Tokenize([string]$Profile.LaunchArgs)
            for($i=0;$i -lt $tokens.Length;$i++){
                if($tokens[$i] -notmatch '^--?(?:server-)?port(?:=(.*))?$'){continue}
                $port=if($Matches.ContainsKey(1)){$Matches[1]}else{$tokens[$i+1]}
                if($port -notmatch '^[0-9]{1,5}$' -or [int]$port -lt 1 -or [int]$port -gt 65534){Refuse $reason}
            }
        }
    }
    if($Profile.Executable -match '\.bat\z' -or $Profile.KnownGame -eq '7DaysToDie'){
        [void](Get-DesktopSpecialLauncherPlan -Profile $Profile)
    }
}

function Get-DesktopManagedBatchPath([string]$Name,[switch]$Create,[string]$PortableRoot=$script:Root){
    if($Name -cnotmatch '^\.ecc-managed-[0-9a-f]{32}\.bat\z'){throw 'Invalid managed launcher name.'}
    $work=LocalPath ([IO.Path]::Combine($PortableRoot,'Requirements\GameWork\Launchers'))
    if($work -match '[%&|<>^!]'){throw 'Unsupported batch directory.'}
    if($Create){$work=[Ecc.ConfigFiles]::GameWork($PortableRoot,'Launchers')}
    [Ecc.ConfigFiles]::PathFor($work,$Name)
}

function Assert-DesktopPzLaunch([hashtable]$Profile){
    if($Profile.KnownGame -ne 'ProjectZomboid'){return}
    $plan=Get-EccProfileMemoryPlan $Profile
    if($plan.Error){Refuse $plan.Error}
    if($plan.Mode -ne 'PzBatch'){
        if($Profile.PzHeapOverrideEnabled -eq $true){
            Refuse 'Clear the Project Zomboid RAM override or choose a supported server BAT before starting.'
        }
        return
    }
    if($Profile.EccDesktop.launch -eq 'Managed copy'){
        # LoadProfile verifies the selected receipt against the current vendor
        # and profile. Never fall back to a generated original on a stale copy.
        if(!$Profile.DesktopManagedBatch){Refuse 'Review and reapply the managed BAT in Launcher before starting.'}
        return
    }
    if($Profile.EccDesktop.launch -eq 'Manual' -and $plan.Enabled){
        Refuse 'Manual launch cannot apply a Project Zomboid RAM override. Clear both RAM fields or select Original or Managed copy in Launcher.'
    }
    # Disabled legacy fields are retained in the profile, but the generated
    # launcher must use the vendor bounds. Match the final ServerManager plan.
    $probe=$Profile.Clone()
    if(!$plan.Enabled){$probe.MinRamGB=$null;$probe.MaxRamGB=$null}
    $probe.PzHeapOverrideEnabled=$true
    try{
        $folder=LocalPath ([Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath))
        $path=[Ecc.ConfigFiles]::PathFor($folder,$Profile.Executable)
        $data=Read-DesktopVendorBatch $path
    }catch{Refuse 'Check the Project Zomboid server BAT. Select a readable local launcher in the server folder and verify again.'}
    # Original uses the shared converter directly, without the separate managed
    # option-merging policy. Surface only the converter's fixed repair messages.
    [void](ConvertTo-EccPzHeapLauncher $probe $data.Text)
    $Profile.WorkingDirectory=$folder
}

function Read-DesktopVendorBatch([string]$Path){
    $data=[Ecc.ConfigFiles]::Read($Path,$null)
    if($data.Text.Length -gt 65536 -or $data.Text -match '[^\x09\x0a\x0d\x20-\x7e]' -or $data.Hash -cne [Ecc.ConfigFiles]::Hash([Text.Encoding]::ASCII.GetBytes($data.Text))){throw 'Unsupported encoding.'}
    return $data
}

function Invoke-DesktopLauncher {
    param([hashtable]$Profile,[ValidateSet('Inspect','Apply','Restore')][string]$Operation='Inspect',[hashtable]$PendingCopy,
        [string]$PortableRoot=$script:Root)
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $watch=[Diagnostics.Stopwatch]::StartNew()
    $draft=$null
    $meta=$Profile.EccDesktop
    $receipt=$meta.managedLauncher
    $active=$meta.launch -eq 'Managed copy'
    $exe=[string]$Profile.Executable
    $result=@{state='Original';message='The original launcher is selected.';canApply=$false;canRestore=($active -or !!$receipt);managedFile=''
        argumentSource='batch';argumentForwarding='unknown'
        argumentMessage='The batch file controls the server command. ECC cannot confirm whether it passes profile arguments to the server.'}
    try{
        if($exe -match '\.lnk$'){
            $result.argumentSource='shortcut'
            $result.argumentMessage='The shortcut supplies its own arguments. ECC adds profile arguments after them.'
        }elseif($exe -notmatch '\.(bat|cmd)$'){
            $result.argumentSource='direct'
            $result.argumentForwarding='direct'
            $result.argumentMessage='ECC supplies the profile arguments directly to the launch target.'
        }elseif($active -and $Operation -ne 'Restore'){
            $result.argumentSource='managed'
            $result.argumentMessage='ECC must verify the managed copy before it can pass the profile arguments.'
        }
        if($Operation -eq 'Restore'){
            if(!$meta){$meta=@{};$Profile.EccDesktop=$meta}
            $meta.Remove('managedLauncher')
            $meta.launch='Original'
            $result=Invoke-DesktopLauncher -Profile $Profile -Operation Inspect -PortableRoot $PortableRoot
            $result.message='Original launcher selected. Previous copies remain on disk. '+$result.message
            return $result
        }
        if($exe -notmatch '\.bat$'){
            $result.state='Direct'
            $result.message='ECC uses the saved launch target directly. Managed copies require a supported BAT.'
            if($Operation -eq 'Apply'){throw 'Unsupported.'}
            return $result
        }
        $folder=LocalPath ([Environment]::ExpandEnvironmentVariables([string]$Profile.FolderPath))
        $arguments=[string]$Profile.LaunchArgs
        if($folder.Length -le 3 -or $folder -match '[%&|<>^!]' -or $exe -match '^\.ecc-|[%&|<>^!]' -or
           $arguments -match '[\x00-\x1f&|<>^%!()]|\\\\' -or ($arguments.Split('"').Length % 2) -eq 0){throw 'Unsafe expansion.'}
        $source=[Ecc.ConfigFiles]::PathFor($folder,$exe)
        $data=Read-DesktopVendorBatch $source
        $dependencies=@{vendorHash=$data.Hash}
        $text=New-DesktopBatchText $Profile $data.Text $dependencies
        if($dependencies.sevenDefault){$result.sevenDefault=$true}
        # The batch now lives under ECC. ServerManager starts it in the vendor
        # directory when the source used the approved cd /d "%~dp0" prologue.
        $changeDirectory=$text -match '(?im)^[ \t]*@?cd /d "%~dp0"[ \t]*(?=\r?$)'
        if($changeDirectory){$text=$text -replace '(?im)^[ \t]*@?cd /d "%~dp0"[ \t]*(?=\r?$)','@rem ECC started in the original launcher directory'}
        # Keep argument contents and absolute paths out of portable receipts.
        $argumentHashes=@{}
        if($dependencies.winArgs -and ($active -or $Operation -eq 'Apply')){
            $dependencies.jvmArgs='user_jvm_args.txt'
            foreach($key in 'winArgs','jvmArgs'){
                $argPath=LocalPath ([IO.Path]::Combine($folder,$dependencies[$key]))
                $argumentHashes[$key]=([Ecc.ConfigFiles]::Read($argPath,$null)).Hash
            }
        }
        # Only infer parameter use after validating the single server command.
        # Ignore comments, echo and other lines that may mention parameters.
        if(!$active){
            $invocation=(($data.Text -replace '[ \t]+\^\r?\n[ \t]*',' ') -split '\r?\n') |
                Where-Object {$_ -match '^\s*@?(?:start\s+|java(?:\.exe)?\s+|(?:"[\w .\\-]+\.exe"|[\w.\\-]+\.exe)(?:\s+|$))'} |
                Select-Object -First 1
            if($dependencies.sevenDefault -or $dependencies.ContainsKey('valheim')){
                $result.argumentForwarding='all'
                $result.argumentMessage='ECC combines the dedicated server defaults with profile settings at launch. The vendor BAT stays unchanged.'
            }elseif($invocation -match '\s+%\*(?:\s|$)'){
                $result.argumentForwarding='all'
                $result.argumentMessage='The original BAT forwards all profile arguments through %*. Its own options still apply. Avoid duplicate switches.'
            }elseif($dependencies.pzBatch -and $invocation -match '\s+%1\s+%2\s*$' -and
                [regex]::Matches($invocation,'%[12]').Count -eq 2 -and $arguments -cmatch '^\s*[\w.-]+\s+[\w.-]+\s*$'){
                # Numbered cmd parameters forward this pair only. Do not
                # extrapolate to quoted values, extra arguments or other BATs.
                $result.argumentForwarding='all'
                $result.argumentMessage='The original BAT passes the two current arguments through %1 and %2. Additional arguments would not be passed.'
            }elseif($invocation -match '\s+%[12](?:\s|$)'){
                $result.argumentForwarding='partial'
                $result.argumentMessage='The original BAT uses numbered parameters. Only the referenced positions reach the server.'
            }elseif($invocation){
                $result.argumentForwarding='none'
                $result.argumentMessage='The original BAT does not forward profile arguments. Use a managed copy to apply those settings.'
            }
        }
        $bytes=[Text.Encoding]::ASCII.GetBytes($text)
        $hash=[Ecc.ConfigFiles]::Hash($bytes)
        $result.canApply=$true
        if($Operation -eq 'Apply'){
            $name='.ecc-managed-'+[guid]::NewGuid().ToString('N')+'.bat'
            $null=Get-DesktopManagedBatchPath $name -PortableRoot $PortableRoot
            $draft=[Ecc.ManagedBatch]::Prepare($PortableRoot,$name,$bytes)
            if(([Ecc.ConfigFiles]::Read($source,$null)).Hash -cne $data.Hash){throw 'Verification failed.'}
            $receipt=@{file=$name;source=$exe;vendorHash=$data.Hash;copyHash=$hash}
            if($argumentHashes.Count){$receipt.argumentHashes=$argumentHashes}
            if(!$meta){$meta=@{};$Profile.EccDesktop=$meta}
            $meta.managedLauncher=$receipt
            $meta.launch='Managed copy'
            $active=$true
            $result.argumentSource='managed'
            $result.canRestore=$true
        }
        if(!$active){$result.message='Apply to forward profile arguments after the vendor options. The original BAT stays unchanged.';return $result}
        if(!$receipt){$result.state='Pending';$result.message='Apply the managed copy or restore the original before starting.';return $result}
        $result.state='Changed'
        $result.message='Launcher, Java argument files or heap settings changed. Review and reapply, or restore the original.'
        foreach($key in $argumentHashes.Keys){
            if(!$receipt.argumentHashes -or $receipt.argumentHashes.$key -cne $argumentHashes[$key]){return $result}
        }
        if($receipt.file -notmatch '^\.ecc-managed-[0-9a-f]{32}\.bat$' -or $receipt.source -cne $exe -or $receipt.vendorHash -cne $data.Hash -or $receipt.copyHash -cne $hash){return $result}
        if(!$draft){
            $path=Get-DesktopManagedBatchPath $receipt.file -PortableRoot $PortableRoot
            if(![IO.File]::Exists($path) -or ([Ecc.ConfigFiles]::Read($path,$null)).Hash -cne $hash){return $result}
        }
        $result.managedFile=$receipt.file
        $result.useVendorDirectory=$changeDirectory -or $dependencies.pzBatch
        $result.state='Ready'
        $result.argumentForwarding='all'
        $result.argumentMessage='The verified ECC copy passes profile arguments through %* after the retained launcher options. The original BAT stays unchanged.'
        $result.message='Verified managed copy. Profile arguments follow the vendor options.'
        # The profile worker retains the verified handle through its save.
        # Standalone callers own the copy as soon as Apply returns Ready.
        if($draft){
            if($null -ne $PendingCopy){$PendingCopy.batch=$draft}else{$draft.Dispose()}
            $draft=$null
        }
        return $result
    }catch{
        $result.state='Unsupported'
        $result.canApply=$false
        $result.message='ECC cannot safely generate a managed copy. Check the local BAT, single server command, arguments, Java argument files and heap bounds.'
        if($Operation -ne 'Inspect'){throw [IO.InvalidDataException]::new($result.message)}
        return $result
    }finally{
        if($draft){try{$draft.Discard()}finally{$draft.Dispose()}}
        $result.durationMs=$watch.ElapsedMilliseconds
    }

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-DesktopLauncher' $eccSpan $eccFailed}
    }
}
