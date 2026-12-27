# Read-only worker. Return only fixed guidance and locally validated repair candidates.
function Invoke-DesktopVerification($p,$row,$mode){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {
    if($mode -cnotin 'offline','settings','files','connection'){Fail 'Choose a verification mode.'}
    $findings=[Collections.Generic.List[object]]::new()
    $notes=[Collections.Generic.List[string]]::new()
    $discovery=@{}
    function Add-VerificationResult($severity,$action,[string]$message){
        $findings.Add(@{severity=$severity;action=$action;message=$message})
        if($severity -in 'ready','untested'){$notes.Add($message)}
    }
    function Complete-VerificationResult([string]$status){
        $severity='ready'
        foreach($level in 'blocked','mismatch','pending','optional'){
            if($findings.severity -contains $level){$severity=$level;break}
        }
        if(!$status){$status=if($severity -eq 'ready'){'checked'}else{'attention'}}
        if($status -in 'untested','reachable'){$severity='untested'}
        if($mode -ne 'connection'){
            if($severity -eq 'ready'){Add-VerificationResult ready verify 'No issues found in the checks performed.'}
            Add-VerificationResult untested connections 'Connection untested.'
        }
        @{status=$status;severity=$severity;message=($findings.message -join ' ');findings=$findings.ToArray();notes=$notes.ToArray();discovery=$discovery}
    }
    $route=@{RCON='Rcon';Telnet='Telnet';REST='Rest';'HTTPS API'='SatisfactoryApi'}[[string]$row.protocol]
    $address=if($route){[string]$p[$route+'Host']}
    $port=0
    if($route){[void][int]::TryParse([string]$p[$route+'Port'],[ref]$port)}
    $validRoute=$route -and $address -in '','localhost','127.0.0.1','::1' -and $port -ge 1 -and $port -le 65535 -and
        (!$row.address -or $row.address -eq $address) -and $row.remote -eq $port
    if($mode -eq 'connection'){
        # Only the saved loopback endpoint. No DNS, credentials, commands or automatic probes.
        if(!$route){
            Add-VerificationResult untested connections 'This route has no TCP endpoint. Check console output through Server Control.'
            return Complete-VerificationResult untested
        }
        if(!$validRoute){
            Add-VerificationResult mismatch connections 'Connections: save a matching loopback host and valid port before testing.'
            return Complete-VerificationResult attention
        }
        $ip=if($address -eq '::1'){[Net.IPAddress]::IPv6Loopback}else{[Net.IPAddress]::Loopback}
        $client=[Net.Sockets.TcpClient]::new($ip.AddressFamily)
        try{
            if(!$client.ConnectAsync($ip,$port).Wait(1500)){Add-VerificationResult mismatch connections 'Local connection timed out. Check the running server and port.'}
            else{
                Add-VerificationResult untested connections 'Local TCP port accepted a connection. Authentication and protocol behavior remain untested.'
                return Complete-VerificationResult reachable
            }
        }catch{Add-VerificationResult mismatch connections 'Local TCP connection failed. Check the running server and port.'}
        finally{$client.Dispose()}
        return Complete-VerificationResult attention
    }
    $credentialMissing=$false
    if($route){
        $key=if($route -eq 'SatisfactoryApi'){'SatisfactoryApiToken'}else{$route+'Password'}
        $credentialMissing=[string]::IsNullOrWhiteSpace($p[$key])
        $dependsOnRoute=($route -eq 'Rest' -and $p.SaveMethod -eq 'rest') -or
            ($route -eq 'SatisfactoryApi' -and 'SatisfactoryApi' -in $p.StopMethod,$p.SaveMethod)
        $routeSeverity=if($dependsOnRoute){'mismatch'}else{'optional'}
        $routeImpact=if($dependsOnRoute){'Configured save or stop operations may fail.'}
            elseif('stdin' -in $p.StopMethod,$p.SaveMethod){'Console input is configured separately.'}
            else{'Remote controls may be unavailable.'}
    }
    if($mode -in 'offline','settings'){
        if($row.id -eq 'pw' -and $p.RestPollOnlyWhenRunning -eq $false){
            Add-VerificationResult blocked connections 'Offline REST polling is blocked because ECC cannot verify the listener owner. Enable Poll REST only while running.'
        }
        if($row.id -eq 'pw' -and $p.RestProtocol -and $p.RestProtocol -notin 'http','https'){
            Add-VerificationResult blocked connections 'Select HTTP or HTTPS. ECC will not send credentials using an unknown REST protocol.'
        }
        # Check dormant routes too. Server Control validates all of them before launch.
        foreach($field in 'SatisfactoryApiHost','TelnetHost','RestHost','RconHost'){
            if($p[$field] -and $p[$field] -notin 'localhost','127.0.0.1','::1'){
                Add-VerificationResult blocked connections "$field prevents local startup. Review the endpoint in Server Manager."
            }
        }
        if($p.StopMethod -notin '','stdin','processKill','processName','SatisfactoryApi' -or
           $p.SaveMethod -notin '','none','stdin','rest','SatisfactoryApi'){
            Add-VerificationResult blocked shutdown 'Shutdown transport is unsupported. Review the save and stop methods.'
        }
        try{[void](Test-ProfileSafety -Profile $p)}catch{Add-VerificationResult blocked commands 'Review unsafe profile command definitions.'}
        foreach($field in $limits.Keys){
            if(!$row.ContainsKey($field) -or $field -eq 'remote'){continue}
            $min=if($field -in 'warning','idleFirst','idleEmpty','restartDelay','retries'){0}else{1}
            if($row[$field] -notmatch '^\d{1,5}$' -or [int]$row[$field] -lt $min -or [int]$row[$field] -gt $limits[$field]){
                $page=if($field -in 'capacity','port'){'general'}elseif($field -in 'poll','cpu','memory'){'monitor'}elseif($field -eq 'retries'){'safety'}else{'automation'}
                Add-VerificationResult mismatch $page "Check $field range."
            }
        }
        if($row.auto -and $row.restart -and [int]$row.warning -ge [int]$row.restart){Add-VerificationResult mismatch automation 'Automation: shorten the restart warning.'}
        if($row.ram -and [int]$row.minRam -gt [int]$row.ram){Add-VerificationResult blocked launcher 'Launcher: minimum RAM exceeds maximum.'}
        if(!$p.FolderPath -or !$p.Executable){Add-VerificationResult blocked launcher 'Launcher: set the folder and executable.'}
        if($p.LaunchArgs -match '\\\\|[\x00\r\n]' -or ([regex]::Matches([string]$p.LaunchArgs,'"').Count % 2)){Add-VerificationResult blocked launcher 'Launcher: review quoting, network paths and line breaks.'}
        if($route){
            if(!$validRoute){Add-VerificationResult mismatch connections 'Connections: check loopback address and port.'}
        }elseif($row.protocol -and $row.protocol -notin 'Console','Disabled'){Add-VerificationResult mismatch connections 'Connections: unsupported command route.'}
    }
    $credentialReviewed=$false
    if($mode -in 'offline','files'){
        . "$PSScriptRoot\Credentials.ps1"
        . "$PSScriptRoot\ProfileDiscovery.ps1"
        $folder=try{LocalPath ([Environment]::ExpandEnvironmentVariables([string]$p.FolderPath))}catch{$null}
        if(![IO.Directory]::Exists($folder) -or $folder.Length -le 3){Add-VerificationResult blocked launcher 'Launcher: server folder missing or inaccessible.'}
        else{
            try{$discovery=Find-DesktopProfileResources -Profile $p}
            catch{$discovery=@{};Add-VerificationResult untested files 'Automatic discovery was incomplete. Review the saved paths.'}
            $targets=@{}
            $exe=[string]$p.Executable
            if($exe -notin 'java','java.exe'){
                if($exe -notmatch '\.(exe|bat|jar|lnk)$'){Add-VerificationResult blocked launcher 'Select a supported EXE, BAT, JAR or shortcut.'}
                else{$targets['Launch file']=$exe}
            }
            if($exe -in 'java','java.exe' -or $exe -match '\.jar$'){
                $java=$discovery.javaOnPath
                if($p.DesktopJavaPath){
                    $java=try{
                        $localJava=LocalPath $p.DesktopJavaPath
                        [IO.Path]::GetFileName($localJava) -eq 'java.exe' -and [IO.File]::Exists($localJava)
                    }catch{$false}
                }
                if(!$java){
                    if($discovery.java){Add-VerificationResult blocked java 'The current Java command is unavailable. Review and select the detected runtime before launching.'}
                    else{Add-VerificationResult blocked java 'Java is unavailable for this launch. Locate a local java.exe or install Java.'}
                }
                if($p.LaunchArgs -match '(?:^|\s)-jar\s+("[^"]+"|\S+)'){$targets['Java archive']=$Matches[1].Trim('"')}
                elseif($exe -in 'java','java.exe'){Add-VerificationResult untested launcher 'No -jar argument. Check the Java entry point manually.'}
            }
            if($row.id -eq 'hy'){
                if($exe -notmatch '\.jar$' -and !$targets['Java archive']){$targets['HytaleServer.jar']='HytaleServer.jar'}
                $targets['Hytale assets']=if($p.AssetFile){$p.AssetFile}elseif($p.LaunchArgs -match '(?:^|\s)--assets(?:\s+|=)("[^"]+"|\S+)'){$Matches[1].Trim('"')}else{'Assets.zip'}
            }
            if($row.id -eq 'spt'){
                $fika=if($folder -notmatch '%'){(Get-EccFikaInstallation $p).Status}else{'Unknown'}
                if($fika -ne 'Detected'){
                    if($p.EnableFikaHeadlessManager){Add-VerificationResult optional files 'Optional Fika manager unavailable. Check installation or disable Fika auto-start.'}
                    else{Add-VerificationResult untested files 'Optional Fika manager unavailable. Auto-start is off.'}
                }
            }
            foreach($label in $targets.Keys){
                try{
                    $file=LocalPath ([IO.Path]::Combine($folder,$targets[$label]))
                    if(!$file.StartsWith($folder.TrimEnd('\')+'\',[StringComparison]::OrdinalIgnoreCase) -or ![IO.File]::Exists($file)){Add-VerificationResult blocked launcher "$label missing or outside the server folder.";continue}
                    $stream=[IO.File]::Open($file,'Open','Read','ReadWrite')
                    try{if(!$stream.Length){Add-VerificationResult blocked launcher "$label is empty."}}finally{$stream.Dispose()}
                }catch{Add-VerificationResult blocked launcher "$label inaccessible or unsafe."}
            }
            if($exe -match '\.bat$'){
                . "$PSScriptRoot\ManagedLauncher.ps1"
                $managed=$p.EccDesktop.launch -eq 'Managed copy'
                try{
                    $plan=Invoke-DesktopLauncher -Profile $p -Operation inspect
                    if($managed -and $plan.state -ne 'Ready'){Add-VerificationResult blocked launcher $plan.message}
                    elseif(!$managed -and $p.LaunchArgs -and $plan.argumentForwarding -ne 'all'){
                        $forwarding=if($plan.argumentForwarding -eq 'unknown'){'untested'}else{'mismatch'}
                        Add-VerificationResult $forwarding launcher $plan.argumentMessage
                    }
                }catch{
                    if($managed){Add-VerificationResult blocked launcher 'Unable to verify the managed copy.'}
                    else{Add-VerificationResult untested launcher 'Original batch parameter forwarding could not be checked.'}
                }
            }
            foreach($rootField in 'ConfigRoot','ServerLogRoot','ServerLogPath'){
                if(!$p[$rootField]){continue}
                $action=if($rootField -eq 'ConfigRoot'){'config'}else{'logs'}
                $raw=[Environment]::ExpandEnvironmentVariables([string]$p[$rootField])
                if($rootField -eq 'ServerLogPath' -and $p.LogStrategy -eq 'NewestFile' -and $raw -match '[*?]'){
                    # Server Control reads a wildcard as a directory and log pattern.
                    $raw=[IO.Path]::GetDirectoryName($raw)
                    if(!$raw){continue}
                }
                try{$location=LocalPath ([IO.Path]::Combine($folder,$raw))}
                catch{
                    $severity=if($action -eq 'logs'){'blocked'}else{'mismatch'}
                    Add-VerificationResult $severity $action "$rootField requires a safe local path."
                    continue
                }
                $isFile=$rootField -eq 'ServerLogPath' -and $raw -notmatch '[*?]' -and $p.ServerLogPath -notmatch '[*?]'
                try{
                    if($isFile){
                        $stream=[IO.File]::Open($location,'Open','Read','ReadWrite,Delete')
                        $stream.Dispose()
                    }else{[void]([IO.Directory]::EnumerateFileSystemEntries($location)|Select-Object -First 1)}
                }catch{
                    if($discovery[$rootField] -and $discovery[$rootField] -ne $location){
                        Add-VerificationResult mismatch $action "$rootField is unavailable. Review the detected alternative."
                    }elseif($_.Exception.GetBaseException() -is [IO.FileNotFoundException] -or $_.Exception.GetBaseException() -is [IO.DirectoryNotFoundException]){
                        Add-VerificationResult pending $action "$rootField is missing. Check the path or verify again after first launch."
                    }else{Add-VerificationResult mismatch $action "$rootField cannot be read. Check the path and permissions."}
                }
            }
            $configMissing=$false
            try{
                $config=if($row.config){LocalPath ([IO.Path]::Combine($folder,$row.config))}
                    elseif($row.id -in 'mc','dz','pw','pz'){Resolve-CredentialConfig $p $p.KnownGame}
                if((!$config -or ![IO.File]::Exists($config)) -and $discovery.config){
                    if($row.config){Add-VerificationResult mismatch config 'The selected config is missing. Review the detected config before switching.'}
                    else{
                        $config=LocalPath ([IO.Path]::Combine($folder,$discovery.config))
                        Add-VerificationResult untested config 'Checking a detected config. Confirm this is the file used by the server.'
                    }
                }
                if(!$config){Add-VerificationResult untested config 'No config selected. Syntax untested.'}
                elseif(![IO.File]::Exists($config)){
                    $configMissing=$true
                    if(!$discovery.config){
                        $severity=if($row.id -in 'mc','pz','pw','sf','hy' -or $row.waiting){'pending'}else{'mismatch'}
                        Add-VerificationResult $severity config 'Config missing. Check the selected path and verify again after first launch.'
                    }
                }else{
                    $text=[Ecc.ConfigFiles]::Read($config,$null).Text
                    switch([IO.Path]::GetExtension($config)){
                        '.xml' {
                            $reader=[Xml.XmlReader]::Create([IO.StringReader]::new($text),[Xml.XmlReaderSettings]@{DtdProcessing='Prohibit';XmlResolver=$null})
                            try{while($reader.Read()){}}finally{$reader.Dispose()}
                        }
                        '.json' {if(!$text.Trim()){throw 'Empty'}; $null=ConvertFrom-Json -InputObject $text -ErrorAction Stop}
                        default {Add-VerificationResult untested config 'Config readable. Full syntax untested for this format.'}
                    }
                }
            }catch [Xml.XmlException]{Add-VerificationResult mismatch config "Config Editor: invalid XML at line $($_.Exception.LineNumber)."}
            catch{Add-VerificationResult mismatch config 'Config Editor: inaccessible, unsafe or malformed config.'}
            if($route){
                try{
                    $detail=Invoke-DesktopCredentials $p @{mode='inspect';protocol=$row.protocol}
                    $credentialReviewed=$true
                    switch($detail.status){
                        'missing' {Add-VerificationResult $routeSeverity credentials "$route needs a server credential or valid port. $routeImpact"}
                        'disabled' {Add-VerificationResult $routeSeverity credentials "$route is disabled in the server config. $routeImpact"}
                        'mismatch' {Add-VerificationResult mismatch import "$route settings differ. Review before importing the server credential and port into ECC."}
                        'waiting' {
                            if(!$configMissing){Add-VerificationResult pending credentials $detail.message}
                        }
                        'profile' {
                            if($credentialMissing){Add-VerificationResult $routeSeverity credentials "$route needs a saved credential. $routeImpact"}
                            else{Add-VerificationResult untested credentials $detail.message}
                        }
                    }
                }catch{
                    $credentialReviewed=$true
                    Add-VerificationResult $routeSeverity credentials "Unable to inspect the $route server config. $routeImpact"
                }
            }
        }
    }
    if(!$credentialReviewed -and $credentialMissing){
        Add-VerificationResult $routeSeverity credentials "$route needs a saved credential. $routeImpact"
    }
    return Complete-VerificationResult
    }catch{$eccFailed=$true;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Invoke-DesktopVerification' $eccSpan $eccFailed}
    }
}
