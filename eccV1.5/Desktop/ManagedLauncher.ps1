# ProfileBridge and ServerBridge workers only. Never return script text, command
# arguments or raw I/O errors to the web view. Keep original launchers intact.
# For known server programs, remove vendor switches explicitly supplied by
# this profile. Never put profile argument values into a second BAT on disk.
function Merge-DesktopVendorOptions([string]$Command,[string]$Tail,[string]$Arguments){
    if(!$Tail.Trim() -or !$Arguments.Trim()){return $Command+$Tail}
    $keys=@{}
    $pass=$false
    $result=$Command
    foreach($source in @($Arguments,$Tail)){
        $offset=0
        while($offset -lt $source.Length){
            if([char]::IsWhiteSpace($source[$offset])){$offset++;continue}
            # Tokenize simple switches with an optional single value. Reject
            # ambiguous positional, escaped-quote and multi-value syntaxes.
            $option=[regex]::Match($source.Substring($offset),'^(?<key>--?[\w.-]+|nogui)(?:(?:=|\s+(?![-\s]))(?:"[^"]*"|[^\s"]+))?(?=\s|$)')
            if(!$option.Success){throw 'Unsupported option syntax.'}
            $key=$option.Groups['key'].Value
            if($pass){
                if(!$keys.ContainsKey($key)){$result+=' '+$option.Value}
            }else{$keys[$key]=$true}
            $offset+=$option.Length
        }
        $pass=$true
    }
    return $result
}
function New-DesktopBatchText($Profile,[string]$Text,[hashtable]$Dependencies=@{}){
    $probe=$Profile.Clone()
    $probe.PzHeapOverrideEnabled=$true
    $memory=Get-EccProfileMemoryPlan $probe
    if($memory.Mode -eq 'PzBatch'){
        $converted=ConvertTo-EccPzHeapLauncher $probe $Text
        $Text=$converted.Text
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
            if($line -match '^\s*@?set\s+(?:"SteamAppId=\d+"|SteamAppId=\d+)\s*$'){continue}
            # Keep the process in the foreground so ECC owns its lifetime.
            $line=$line -replace '^\s*@?start\s+(?:"[^"%&|<>^!]*"\s+)?(?:/(?:wait|b|normal|high|abovenormal)\s+)*(?=(?:\.\\)?(?:valheim_server|7DaysToDieServer|PalServer|FactoryServer)\.exe(?:\s|$))',''
        }
        if($line -notmatch $pattern){
            if($memory.Mode -ne 'PzBatch' -and $line -notmatch '^\s*@?(?:echo off|setlocal(?: enableextensions)?|cd /d "%~dp0"|pause|rem(?:\s+[^&|<>^%!]*)?)\s*$'){throw 'Unsupported wrapper.'}
            continue
        }
        $count++
        $line=$line -replace '(?:\s+%(?:\*|1|2))+\s*$',''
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
            $line=Merge-DesktopVendorOptions $Matches.command $Matches.tail $Profile.LaunchArgs
        }
        # Keep credentials and user input out of the copy. ServerManager
        # supplies the current profile arguments at runtime through cmd.
        $lines[$i]=$line+' %*'
    }
    if($count -ne 1){throw 'Expected one server command.'}
    # Suppress cmd echo even if the supplier omitted it. Arguments can
    # contain private settings that should not appear in Live Logs.
    return "@echo off`r`n"+($lines -join '')
}

function Invoke-DesktopLauncher {
    param([hashtable]$Profile,[ValidateSet('Inspect','Apply','Restore')][string]$Operation='Inspect')
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $watch=[Diagnostics.Stopwatch]::StartNew()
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
            $result=Invoke-DesktopLauncher -Profile $Profile -Operation Inspect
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
        $data=[Ecc.ConfigFiles]::Read($source,$null)
        if($data.Text.Length -gt 65536 -or $data.Text -match '[^\x09\x0a\x0d\x20-\x7e]' -or $data.Hash -cne [Ecc.ConfigFiles]::Hash([Text.Encoding]::ASCII.GetBytes($data.Text))){throw 'Unsupported encoding.'}
        $dependencies=@{}
        $text=New-DesktopBatchText $Profile $data.Text $dependencies
        # Keep argument contents and absolute paths out of portable receipts.
        $argumentHashes=@{}
        if($dependencies.winArgs -and ($active -or $Operation -eq 'Apply')){
            $dependencies.jvmArgs='user_jvm_args.txt'
            foreach($key in $dependencies.Keys){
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
            if($invocation -match '\s+%\*(?:\s|$)'){
                $result.argumentForwarding='all'
                $result.argumentMessage='The original BAT forwards all profile arguments through %*. Its own options still apply. Avoid duplicate switches.'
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
            $path=[Ecc.ConfigFiles]::PathFor($folder,$name)
            $out=[IO.File]::Open($path,'CreateNew','Write','None')
            try{$out.Write($bytes,0,$bytes.Length);$out.Flush($true)}finally{$out.Dispose()}
            if(([Ecc.ConfigFiles]::Read($source,$null)).Hash -cne $data.Hash -or ([Ecc.ConfigFiles]::Read($path,$null)).Hash -cne $hash){throw 'Verification failed.'}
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
        $path=[Ecc.ConfigFiles]::PathFor($folder,$receipt.file)
        if(![IO.File]::Exists($path) -or ([Ecc.ConfigFiles]::Read($path,$null)).Hash -cne $hash){return $result}
        $result.managedFile=$receipt.file
        $result.state='Ready'
        $result.argumentForwarding='all'
        $result.argumentMessage='The verified ECC copy passes profile arguments through %* after the retained launcher options. The original BAT stays unchanged.'
        $result.message='Verified managed copy. Profile arguments follow the vendor options.'
        return $result
    }catch{
        $result.state='Unsupported'
        $result.canApply=$false
        $result.message='ECC cannot safely generate a managed copy. Check the local BAT, single server command, arguments, Java argument files and heap bounds.'
        if($Operation -ne 'Inspect'){throw [IO.InvalidDataException]::new($result.message)}
        return $result
    }finally{$result.durationMs=$watch.ElapsedMilliseconds}

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-DesktopLauncher' $eccSpan $eccFailed}
    }
}
