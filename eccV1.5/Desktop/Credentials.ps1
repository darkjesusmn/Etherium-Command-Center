# Desktop worker only. Never return file text, parsed secrets, launch arguments
# or raw exceptions to the web UI. Changes run under the profile revision lock.
function Get-ConfigLaunchArguments($p,$game,$folder){
    $line=[string]$p.LaunchArgs
    $exe=[string]$p.Executable
    if($line -match '[\r\n\x00]|\\\"' -or $exe -match '\.lnk$'){
        Fail 'Review the server launcher and quoting before choosing the active config.'
    }
    if($exe -notmatch '\.(bat|cmd)$'){return $line}
    # Read only one literal server invocation. Never execute or expand a script.
    $ambiguous='Cannot confirm the active config from this BAT. Review the server command and argument forwarding in Launcher.'
    $plan=$null
    if($p.EccDesktop.launch -eq 'Managed copy'){
        . "$PSScriptRoot\ManagedLauncher.ps1"
        $plan=Invoke-DesktopLauncher -Profile $p -Operation Inspect
        if($plan.state -ne 'Ready'){Fail $ambiguous}
        $exe=$plan.managedFile
    }
    $path=LocalPath ([IO.Path]::Combine($folder,$exe))
    if(!$path.StartsWith($folder.TrimEnd('\')+'\',[StringComparison]::OrdinalIgnoreCase)){Fail $ambiguous}
    $batch=[Ecc.ConfigFiles]::Read($path,$null)
    if($batch.Text.Length -gt 65536 -or $batch.Text -match '[^\x09\x0a\x0d\x20-\x7e]' -or
       ($plan -and $batch.Hash -cne $p.EccDesktop.managedLauncher.copyHash)){Fail $ambiguous}
    $command=if($game -eq 'ProjectZomboid'){
        '^(?:"\.\\jre(?:32|64)\\bin\\java\.exe"|java(?:\.exe)?)\s+(?:[^\r\n]*?\s+)?zombie\.network\.GameServer(?=\s|$)'
    }else{
        '^(?:start\s+(?:""\s+)?(?:/(?:wait|b|normal|high|abovenormal)\s+)*)?"?(?:\.\\)?7DaysToDieServer(?:\.exe)?"?(?=\s|$)'
    }
    $tail=$null
    foreach($raw in (($batch.Text -replace '[ \t]+\^\r?\n[ \t]*',' ') -split '\r?\n')){
        $entry=$raw.Trim() -replace '^@',''
        if(!$entry -or $entry -match '^(?:echo off|pause|setlocal(?: enableextensions)?|cd /d "%~dp0"|set (?:"?SteamAppId=\d+"?|PZ_CLASSPATH=[^%&|<>^!"]+)|(?:rem |::)[^&|<>^]*)$'){continue}
        if($null -ne $tail -or $entry -notmatch $command){Fail $ambiguous}
        $prefix=$Matches[0]
        if($prefix.Replace('%PZ_CLASSPATH%','') -match '[%&|<>^!]|-(?:servername|cachedir|configfile)\b' -or
           ([regex]::Matches($prefix,'"').Count % 2)){Fail $ambiguous}
        $tail=$entry.Substring($prefix.Length).Trim()
    }
    if($null -eq $tail -or $line -match '[%&|<>^!]'){Fail $ambiguous}
    if($tail -match '(?:^|\s)(%\*|%1(?:\s+%2)?)$'){
        $forward=$Matches[1]
        $tail=$tail.Substring(0,$tail.Length-$forward.Length)
        # CMD positional parameters split on additional delimiters, including '='.
        if($forward -ne '%*' -and ($line -match '[=,;]' -or
           [regex]::Matches($line,'(?:[^\s"]+|"[^"]*")+').Count -gt ($forward -split '\s+').Count)){Fail $ambiguous}
        $tail+=$line
    }elseif($line.Trim()){Fail $ambiguous}
    if($tail -match '[%&|<>^!]|\\\"'){Fail $ambiguous}
    return $tail
}

function Resolve-ActiveGameConfig($p,$game,$folder,$inactive,[ref]$Launch){
    $line=Get-ConfigLaunchArguments $p $game $folder
    if($null -ne $Launch){$Launch.Value=$line}
    $pz=$game -eq 'ProjectZomboid'
    $conflict='Review Config path, ConfigRoot and the effective server command. Keep one matching target and remove duplicate switches.'
    $options=@{}
    $selectors=if($pz){'^[-/]+(?:servername|cachedir)\b'}else{'^[-/]+configfile\b'}
    # Consume whole quoted tokens so a switch in another option's value cannot
    # choose a config. Reject malformed and duplicate selectors, even if equal.
    $tokens=[regex]::Matches($line,'(?:[^\s"]+|"[^"]*")+')
    if(([regex]::Matches($line,'"').Count % 2)){Fail $conflict}
    for($i=0;$i -lt $tokens.Count;$i++){
        $token=$tokens[$i].Value.Replace('"','')
        if($token -notmatch $selectors){continue}
        if($token -notmatch '^-(servername|cachedir|configfile)(?:=(.+))?$'){Fail $conflict}
        $key=$Matches[1]
        $value=$Matches[2]
        if(!$value){
            $i++
            if($i -ge $tokens.Count){Fail $conflict}
            $value=$tokens[$i].Value.Replace('"','')
        }
        if($i+1 -lt $tokens.Count -and $tokens[$i+1].Value -notmatch '^"?[-+/]' ){Fail $conflict}
        if(!$value -or $value -match '^[-\\/]|^[a-z]:(?![\\/])|[%$]|(^|[\\/])\.\.([\\/]|$)' -or $options.ContainsKey($key)){Fail $conflict}
        $options[$key]=$value
    }
    $root=if($p.ConfigRoot){LocalPath ([IO.Path]::Combine($folder,[Environment]::ExpandEnvironmentVariables([string]$p.ConfigRoot)))}
    if($root -match $inactive){Fail 'Select the active config outside backup or archive folders.'}
    $selected=[string]$p.EccDesktop.config
    if($selected){
        if($selected -match '(^|[\\/])\.\.([\\/]|$)|^([\\/]|[a-z]:(?![\\/]))'){Fail $conflict}
        $base=if($root -and $selected -notmatch '[\\/]'){$root}else{$folder}
        $selected=LocalPath ([IO.Path]::Combine($base,$selected))
        $parent=[IO.Path]::GetDirectoryName($selected)
        if($root -and $root.TrimEnd('\') -ne $parent){Fail $conflict}
        $root=$parent
    }
    $working=$folder
    if($p.WorkingDirectory){
        $working=LocalPath ([IO.Path]::Combine($folder,$p.WorkingDirectory))
        if(![IO.Directory]::Exists($working) -or ($p.Executable -match '\.(bat|cmd)$' -and $working -ne $folder)){Fail $conflict}
    }
    if($pz){
        if($options.cachedir){
            $cache=LocalPath ([IO.Path]::Combine($working,$options.cachedir,'Server'))
            if($root -and $root.TrimEnd('\') -ne $cache){Fail $conflict}
            $root=$cache
        }
        if(!$root){$root=LocalPath ([Environment]::ExpandEnvironmentVariables('%USERPROFILE%\Zomboid\Server'))}
        if($options.servername){
            if($options.servername -notmatch '^[\w .()-]+$' -or $options.servername -match '^[ .]|[ .]$'){Fail $conflict}
            $target=[IO.Path]::Combine($root,$options.servername+'.ini')
        }elseif($selected){$target=$selected}
        else{$target=[IO.Path]::Combine($root,'servertest.ini')}
    }elseif($options.configfile){
        $target=LocalPath ([IO.Path]::Combine($working,$options.configfile))
    }elseif($selected){$target=$selected}
    else{$target=[IO.Path]::Combine($working,'serverconfig.xml')}
    $parent=[IO.Path]::GetDirectoryName($target)
    $name=[IO.Path]::GetFileName($target)
    $extension=if($pz){'.ini'}else{'.xml'}
    if(($selected -and $target -ne $selected) -or ($root -and $root.TrimEnd('\') -ne $parent) -or
       $parent -match $inactive -or $name -notmatch '^[\w .()-]+\.(ini|xml)$' -or [IO.Path]::GetExtension($name) -ne $extension){Fail $conflict}
    [Ecc.ConfigFiles]::PathFor($parent,$name)
}

function Resolve-CredentialConfig($p,$game,[ref]$Launch){
    $folder=LocalPath $p.FolderPath
    # Imported profiles can bypass discovery. Reject inactive directory segments
    # before choosing a default file, including a separate Zomboid config root.
    $inactive='(?:^|[\\/])(?:backups?|archives?|archived|old|\.bak)(?:[ _.-][^\\/]*)?(?:[\\/]|$)'
    if($folder -match $inactive -or ($p.Executable -and [IO.Path]::GetDirectoryName([string]$p.Executable) -match $inactive) -or
       ($p.EccDesktop.config -and [IO.Path]::GetDirectoryName([string]$p.EccDesktop.config) -match $inactive)){
        Fail 'Select the active server installation and config outside backup or archive folders.'
    }
    switch($game){
        Minecraft { $name='server.properties' }
        {$_ -in 'ProjectZomboid','7DaysToDie'} {return Resolve-ActiveGameConfig $p $game $folder $inactive $Launch}
        Palworld {
            $name='PalWorldSettings.ini'
            $folder=LocalPath ([IO.Path]::Combine($folder,'Pal\Saved\Config\WindowsServer'))
            if(![IO.File]::Exists([Ecc.ConfigFiles]::PathFor($folder,$name))){
                $alternate=LocalPath ([IO.Path]::Combine($p.FolderPath,'Saved\Config\WindowsServer'))
                if([IO.File]::Exists([Ecc.ConfigFiles]::PathFor($alternate,$name))){$folder=$alternate}
            }
        }
    }
    if($name -notmatch '^[\w .()-]+\.(ini|properties)$'){
        Fail 'Review the server config filename before syncing credentials.'
    }
    [Ecc.ConfigFiles]::PathFor($folder,$name)
}

function Edit-CredentialSettings($source,$game,$settings,$write){
    $text=$source.Text
    if([string]::IsNullOrWhiteSpace($text) -or $text.Contains([char]0)){
        Fail 'The config is empty or malformed. Review it in Config Editor before syncing.'
    }
    if($game -eq 'Minecraft' -and $text -match '(?m)(?<!\\)(?:\\\\)*\\\r?$'){
        Fail 'Review multiline properties in Config Editor before syncing.'
    }
    if($game -eq '7DaysToDie'){
        $xml=[Xml.XmlDocument]::new()
        $xml.PreserveWhitespace=$true
        $xml.XmlResolver=$null
        if($text -match '<!DOCTYPE'){Fail 'Unsupported server XML. Review it in Config Editor.'}
        $xml.LoadXml($text)
    }
    if($game -eq 'Palworld'){
        $rows=[regex]::Matches($text,'(?im)^[ \t]*OptionSettings[ \t]*=[ \t]*\(([^\r\n]*)\)[ \t]*\r?$')
        if($rows.Count -ne 1){Fail 'Expected one Palworld OptionSettings row. Review the INI in Config Editor.'}
        $row=$rows[0].Groups[1]
        $text=$row.Value
        # A comma inside a quoted description is not a field boundary.
        $quoted=[regex]::Matches($text,'"([^"\\]|\\.)*"')
        if([regex]::Replace($text,'"([^"\\]|\\.)*"','').Contains('"')){
            Fail 'Review unbalanced quotes in Palworld settings before syncing.'
        }
    }
    $values=@{}
    foreach($key in $settings.Keys){
        if($game -eq '7DaysToDie'){
            $nodes=$xml.SelectNodes("/ServerSettings/property[@name='$key']/@value")
            if($nodes.Count -ne 1){Fail 'Expected one entry per Telnet setting in serverconfig.xml.'}
            $values[$key]=$nodes[0].Value
            if($write){$nodes[0].Value=$settings[$key]}
            continue
        }
        $escaped=[regex]::Escape($key)
        $pattern=if($game -eq 'Palworld'){'(?i)(?:^|,)[ \t]*'+$escaped+'[ \t]*=[ \t]*("[^"]*"|[^,"]*)(?=,|$)'}
                 else{'(?m)^[ \t]*'+$escaped+'[ \t]*[=:][ \t]*([^\r\n]*)'}
        $hits=[regex]::Matches($text,$pattern)
        if($game -eq 'Palworld'){
            $hits=@(foreach($hit in $hits){
                $inside=$false
                foreach($span in $quoted){
                    if($hit.Index -gt $span.Index -and $hit.Index -lt $span.Index+$span.Length){$inside=$true;break}
                }
                if(!$inside){$hit}
            })
        }
        if($hits.Count -gt 1){Fail 'Duplicate connection settings. Resolve them in Config Editor before syncing.'}
        $value=[string]$settings[$key]
        if($game -eq 'Palworld' -and $key -in 'AdminPassword','RESTAPIKey'){$value='"'+$value+'"'}
        if(!$hits.Count){
            if($write){
                if($game -eq 'Palworld'){$text+=','+$key+'='+$value}
                else{
                    if($text -and !$text.EndsWith("`n") -and !$text.EndsWith("`r")){$text+=$source.NewLine}
                    $text+=$key+'='+$value+$source.NewLine
                }
            }
            continue
        }
        $capture=$hits[0].Groups[1]
        $values[$key]=$capture.Value
        if($game -eq 'Palworld'){$values[$key]=$capture.Value.Trim('"')}
        if($write){$text=$text.Remove($capture.Index,$capture.Length).Insert($capture.Index,$value)}
        if($write -and $game -eq 'Palworld'){$quoted=[regex]::Matches($text,'"([^"\\]|\\.)*"')}
    }
    if($game -eq '7DaysToDie'){$text=$xml.OuterXml}
    if($game -eq 'Palworld'){$text=$source.Text.Remove($row.Index,$row.Length).Insert($row.Index,$text)}
    @{text=$text;values=$values}
}

function Assert-CredentialValue($value){
    # A rescan reads external data. Enforce the same transport boundary as
    # manual entry before it can reach a line protocol or HTTP request.
    if($value -isnot [string] -or !$value -or $value.Length -gt 2048 -or $value -match '[\p{Cc}\p{Zl}\p{Zp}]|^\s|\s$'){
        Fail 'Use a nonempty credential of up to 2048 characters without control characters or surrounding whitespace.'
    }
}
function Invoke-DesktopCredentials($p,$request){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $mode=[string]$request.mode
    if($mode -notin 'inspect','rescan','apply'){Fail 'Choose inspect, rescan or apply.'}
    $protocol=[string]$request.protocol
    if(!$protocol){$protocol=$p.EccDesktop.protocol}
    $route=@{'RCON'='Rcon';Telnet='Telnet';REST='Rest';'HTTPS API'='SatisfactoryApi'}[[string]$protocol]
    $result=@{changed=$false;configured=$false;fileReady=$false;supported=$false;remote=0;status='unsupported';message='This protocol has no managed password or API token.'}
    if(!$route){return $result}
    $field=if($route -eq 'SatisfactoryApi'){'SatisfactoryApiToken'}else{$route+'Password'}
    # Palworld uses Basic admin credentials. Keep legacy API keys separate.
    if($p.KnownGame -eq 'Palworld' -and $route -eq 'Rest'){$field='AdminPassword'}
    $port=[int]$p[$route+'Port']
    $result.remote=$port
    $result.supported=$true
    $result.configured=![string]::IsNullOrWhiteSpace($p[$field])
    $game=[string]$p.KnownGame
    $keys=switch("$game/$route"){
        'Minecraft/Rcon' {'rcon.password','rcon.port','enable-rcon'}
        'ProjectZomboid/Rcon' {'RCONPassword','RCONPort'}
        '7DaysToDie/Telnet' {'TelnetPassword','TelnetPort','TelnetEnabled'}
        'Palworld/Rest' {'AdminPassword','RESTAPIPort','RESTAPIEnabled'}
        'Palworld/Rcon' {'AdminPassword','RCONPort','RCONEnabled'}
    }
    # Only field names and the saved port belong in the review. Never echo a secret.
    $result.reviewFields=@($field+' = [hidden]')
    if($game -eq 'Palworld' -and $keys){
        $result.reviewFields+='Changes the shared administrator password used by REST and RCON. The legacy API key stays unchanged.'
    }
    if($keys){
        $result.reviewFields+=@(($keys[0]+' = [hidden]'),($keys[1]+' = '+$port))
        if($keys.Count -gt 2){$result.reviewFields+=($keys[2]+' = true')}
    }
    $write=$mode -eq 'apply'
    $secret=$null
    if($write){
        $secret=$request.password
        if($request -is [Collections.IDictionary]){[void]$request.Remove('password')}
        Assert-CredentialValue $secret
        if($request.remote){$port=[int]$request.remote}
        if($port -lt 1 -or $port -gt 65535){Fail 'Set a valid connection port first.'}
    }
    if(!$keys){
        $result.status='profile'
        $result.message='Profile credential only. Configure the matching credential on the server separately.'
        if(!$write){return $result}
    }else{
        $path=Resolve-CredentialConfig $p $game
        if(![IO.File]::Exists($path)){
            $result.status='waiting'
            $result.message='Config file missing. Check the folder or start the server once, stop it, then rescan. Nothing was changed.'
            return $result
        }
        $result.fileReady=$true
        if($write -and (($game -eq 'Minecraft' -and $secret -match '[\\]|[^ -~]') -or ($game -eq 'Palworld' -and $secret -match '["\\,()]'))){
            Fail 'This credential contains characters that require escaping in the server configuration.'
        }
        $settings=[ordered]@{}
        $settings[$keys[0]]=$secret
        $settings[$keys[1]]=[string]$port
        if($keys.Count -gt 2){$settings[$keys[2]]=if($game -eq 'Palworld'){'True'}else{'true'}}
        $source=[Ecc.ConfigFiles]::Read($path,$null)
        $parsed=Edit-CredentialSettings $source $game $settings $write
        if($write){
            if($parsed.text -cne $source.Text){
                if($game -in 'ProjectZomboid','7DaysToDie' -and (Resolve-CredentialConfig $p $game) -ne $path){
                    Fail 'The launch target changed. Verify the active config before applying credentials.'
                }
                $saved=[Ecc.ConfigFiles]::Save([IO.Path]::GetDirectoryName($path),[IO.Path]::GetFileName($path),$parsed.text,$source.Hash,$source.CodePage,$source.Bom,$null)
                $source=[Ecc.ConfigFiles]::Read($path,$null)
                if($source.Hash -cne $saved.Hash){Fail 'Config changed during verification. Rescan before continuing.'}
            }
            $parsed=Edit-CredentialSettings $source $game $settings $false
            foreach($key in $settings.Keys){
                if($parsed.values[$key] -cne $settings[$key]){Fail 'Credential readback failed. Review the configuration and rescan.'}
            }
        }
        $secret=$parsed.values[$keys[0]]
        $rawPort=$parsed.values[$keys[1]]
        if([string]::IsNullOrWhiteSpace($secret) -or $rawPort -notmatch '^[0-9]{1,5}$' -or [int]$rawPort -lt 1 -or [int]$rawPort -gt 65535){
            $result.status='missing'
            $result.message='The server config needs a credential and a valid port.'
            return $result
        }
        Assert-CredentialValue $secret
        if($game -eq 'Minecraft' -and $secret.Contains('\')){Fail 'Escaped Minecraft credentials require manual review.'}
        $port=[int]$rawPort
        $result.remote=$port
        if($keys.Count -gt 2 -and $parsed.values[$keys[2]] -ne 'true'){
            $result.status='disabled'
            $result.message='The protocol is disabled in the server config. Apply to enable it.'
            return $result
        }
        $result.status='ready'
        $result.message='Profile and server configuration match. Connectivity has not been tested.'
        if($mode -eq 'inspect'){
            if($p[$field] -cne $secret -or $p[$route+'Port'] -ne $port){
                $result.status='mismatch'
                $result.message='Profile and server settings differ. Rescan to import or apply to overwrite the server settings.'
            }
            return $result
        }
        if($write){$result.message='Server configuration verified. Restart the server to activate changes.'}
    }
    $p[$field]=$secret
    if($game -eq 'Palworld' -and $keys){
        $p.AdminPassword=$secret
        if($route -eq 'Rcon' -or $p.RconPassword -or $p.RconPort){$p.RconPassword=$secret}
    }
    $p[$route+'Port']=$port
    if($route -eq 'Rest'){$p.RestEnabled=$true}
    if($p.EccDesktop -and $p.EccDesktop.protocol -eq $protocol){$p.EccDesktop.remote=$port}
    $result.changed=$true
    $result.configured=$true
    $result.remote=$port
    return $result

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-DesktopCredentials' $eccSpan $eccFailed}
    }
}
