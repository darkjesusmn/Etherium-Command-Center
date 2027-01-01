$script:eccModuleProbe=[AppDomain]::CurrentDomain.GetData('Ecc.ModuleTiming')
if($script:eccModuleProbe){$script:eccImportClock=[Diagnostics.Stopwatch]::StartNew()}
Import-Module (Join-Path $PSScriptRoot 'Operations.psm1')
# Command data preparation and managed UI work. Windows PowerShell 5.1.
function _NormalizeGameIdentity {
        param([string]$Name)
        if ([string]::IsNullOrWhiteSpace($Name)) { return '' }
        return (($Name -replace '[^A-Za-z0-9]', '').ToLowerInvariant())
    }

function _FindCommandCatalogForGame {
        param([object]$Catalog, [string]$GameName)

        if ($null -eq $Catalog -or $null -eq $Catalog.Games -or [string]::IsNullOrWhiteSpace($GameName)) {
            return $null
        }

        $gamesObj = $Catalog.Games
        $props = $gamesObj.PSObject.Properties

        # Exact match
        $exact = $props | Where-Object { $_.Name -eq $GameName } | Select-Object -First 1
        if ($exact) { return $exact.Value }

        # Case-insensitive match
        $ci = $props | Where-Object { $_.Name -ieq $GameName } | Select-Object -First 1
        if ($ci) { return $ci.Value }

        # Fuzzy contains
        $fz = $props | Where-Object { $_.Name -like "*$GameName*" -or $GameName -like "*$($_.Name)*" } | Select-Object -First 1
        if ($fz) { return $fz.Value }

        $normalized = _NormalizeGameIdentity $GameName
        if (-not [string]::IsNullOrWhiteSpace($normalized)) {
            $normalizedMatch = $props | Where-Object { (_NormalizeGameIdentity $_.Name) -eq $normalized } | Select-Object -First 1
            if ($normalizedMatch) { return $normalizedMatch.Value }
        }

        return $null
    }

function _BuildProfileCommandCatalogFallback {
        param([hashtable]$Profile)

        if ($null -eq $Profile) { return $null }

        $rawCommands = New-Object 'System.Collections.Generic.List[object]'
        foreach ($sourceName in @('Commands', 'ExtraCommands')) {
            $source = $null
            try { $source = $Profile[$sourceName] } catch { $source = $null }
            if ($null -eq $source) { continue }

            if ($source -is [System.Collections.IDictionary]) {
                foreach ($entry in $source.GetEnumerator()) {
                    if ($null -eq $entry) { continue }

                    $commandKey = ''
                    try { $commandKey = [string]$entry.Key } catch { $commandKey = '' }
                    if ([string]::IsNullOrWhiteSpace($commandKey)) { continue }

                    $commandValue = $entry.Value
                    $commandType = ''
                    $commandText = ''
                    try { if ($commandValue -and $commandValue.PSObject.Properties['Type']) { $commandType = [string]$commandValue.Type } } catch { $commandType = '' }
                    try { if ($commandValue -and $commandValue.PSObject.Properties['Command']) { $commandText = [string]$commandValue.Command } } catch { $commandText = '' }

                    if ([string]::IsNullOrWhiteSpace($commandText)) { $commandText = $commandKey }

                    $label = (($commandKey -replace '[_\-]+', ' ').Trim())
                    if ([string]::IsNullOrWhiteSpace($label)) { $label = $commandKey }

                    $category = 'Server'
                    switch ($commandType.ToLowerInvariant()) {
                        'rcon'        { $category = 'Remote' }
                        'sendcommand' { $category = 'Console' }
                        'telnet'      { $category = 'Remote' }
                        'rest'        { $category = 'Remote' }
                        'start'       { $category = 'Lifecycle' }
                        'stop'        { $category = 'Lifecycle' }
                        'restart'     { $category = 'Lifecycle' }
                        'status'      { $category = 'Lifecycle' }
                    }

                    $description = if (-not [string]::IsNullOrWhiteSpace($commandType)) {
                        "Runs the profile-defined $commandType command."
                    } else {
                        'Runs the profile-defined command.'
                    }

                    $rawCommands.Add([pscustomobject]@{
                        Id          = $commandKey.ToLowerInvariant()
                        Label       = $label
                        Command     = $commandText
                        Category    = $category
                        Description = $description
                        Source      = 'Profile'
                    }) | Out-Null
                }
            }
        }

        if ($rawCommands.Count -eq 0) { return $null }

        $deduped = @(
            $rawCommands |
            Group-Object Id |
            ForEach-Object { $_.Group | Select-Object -First 1 }
        )

        return [pscustomobject]@{
            SourceNotes = 'Generated from the current profile because the command catalog has no entry for this game.'
            Commands    = $deduped
        }
    }

function _BuildCommandTooltipText {
        param([object]$Command)

        if ($null -eq $Command) { return '' }

        function _NormalizeCommandSentence {
            param([string]$Text)

            if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
            $result = $Text.Trim()
            if ($result -match '[.!?]$') { return $result }
            return ($result + '.')
        }

        function _ConvertCommandDescriptionToPlainEnglish {
            param(
                [string]$Description,
                [string]$CommandText
            )

            $text = if (-not [string]::IsNullOrWhiteSpace($Description)) { $Description.Trim() } else { '' }
            if ([string]::IsNullOrWhiteSpace($text) -and -not [string]::IsNullOrWhiteSpace($CommandText)) {
                $text = "Runs this command: $($CommandText.Trim())"
            }
            if ([string]::IsNullOrWhiteSpace($text)) { return '' }

            $replacements = [ordered]@{
                '^Show '                               = 'Shows '
                '^Display '                            = 'Shows '
                '^List '                               = 'Lists '
                '^Get '                                = 'Gets '
                '^Set '                                = 'Sets '
                '^Toggle '                             = 'Turns '
                '^Enable or disable '                  = 'Turns '
                '^Enable the '                         = 'Turns on the '
                '^Disable the '                        = 'Turns off the '
                '^Enable '                             = 'Turns on '
                '^Disable '                            = 'Turns off '
                '^Create '                             = 'Creates '
                '^Grant '                              = 'Gives '
                '^Give '                               = 'Gives '
                '^Remove '                             = 'Removes '
                '^Add '                                = 'Adds '
                '^Kick '                               = 'Kicks '
                '^Ban '                                = 'Bans '
                '^Unban '                              = 'Unbans '
                '^Teleport '                           = 'Teleports '
                '^Force '                              = 'Forces '
                '^Save '                               = 'Saves '
                '^Stop '                               = 'Stops '
                '^Shut down '                          = 'Shuts down '
                '^Exit '                               = 'Closes '
                '^Reload '                             = 'Reloads '
                '^Switch to '                          = 'Switches to '
                '^Switch '                             = 'Switches '
                '^Spawn '                              = 'Spawns '
                '^Run '                                = 'Runs '
                '^Check whether '                      = 'Checks whether '
                '^Check '                              = 'Checks '
                '^Apply '                              = 'Applies '
                '^Play '                               = 'Plays '
                '^Clear '                              = 'Clears '
                '^View '                               = 'Shows '
                '^Dump '                               = 'Shows '
                '^Make '                               = 'Makes '
            }

            foreach ($pattern in $replacements.Keys) {
                if ($text -match $pattern) {
                    $text = [regex]::Replace($text, $pattern, [string]$replacements[$pattern], 1)
                    break
                }
            }

            $text = $text -replace ' via REST API', ' by using the REST API'
            $text = $text -replace 'Toggle or control ', 'Turns on, turns off, or controls '
            $text = $text -replace 'Toggle ', 'Turns '
            $text = $text -replace ' \(same effect as quit\)', '. This does the same thing as quit'
            $text = $text -replace '^Legacy:\s*', 'Legacy command: '
            $text = $text -replace '^Legacy/Undocumented:\s*', 'Legacy or undocumented command: '

            return (_NormalizeCommandSentence $text)
        }

        function _BuildCommandUsageHelp {
            param([string]$CommandText)

            if ([string]::IsNullOrWhiteSpace($CommandText)) { return @() }

            $tips = New-Object 'System.Collections.Generic.List[string]'
            $template = $CommandText.Trim()
            $tips.Add("Command to send: $template") | Out-Null

            if ($template -match '<[^>]+>') {
                $tips.Add('Use the values inside < > as required parts you must fill in.') | Out-Null
            }
            if ($template -match '\[[^\]]+\]') {
                $tips.Add('Anything inside [ ] is optional.') | Out-Null
            }

            $requiredMatches = [regex]::Matches($template, '<([^>]+)>')
            if ($requiredMatches.Count -gt 0) {
                $requiredParts = @()
                foreach ($match in @($requiredMatches)) {
                    $part = ''
                    try { $part = [string]$match.Groups[1].Value } catch { $part = '' }
                    if ([string]::IsNullOrWhiteSpace($part)) { continue }
                    $part = $part -replace '\|', ' or '
                    $part = $part -replace '\s+', ' '
                    $requiredParts += $part.Trim()
                }
                $requiredParts = @($requiredParts | Select-Object -Unique)
                if ($requiredParts.Count -gt 0) {
                    $tips.Add(('Required parts: {0}.' -f ($requiredParts -join '; '))) | Out-Null
                }
            }

            return @($tips)
        }

        $lines = New-Object 'System.Collections.Generic.List[string]'

        $label = ''
        $commandText = ''
        $description = ''
        $syntax = ''
        $notes = ''

        try { $label = [string]$Command.Label } catch { $label = '' }
        try { $commandText = [string]$Command.Command } catch { $commandText = '' }
        try { $description = [string]$Command.Description } catch { $description = '' }
        try { $syntax = [string]$Command.Syntax } catch { $syntax = '' }
        try { $notes = [string]$Command.Notes } catch { $notes = '' }

        if (-not [string]::IsNullOrWhiteSpace($label)) {
            $lines.Add($label.Trim()) | Out-Null
        }

        $plainDescription = _ConvertCommandDescriptionToPlainEnglish -Description $description -CommandText $commandText
        if (-not [string]::IsNullOrWhiteSpace($plainDescription)) {
            $lines.Add($plainDescription) | Out-Null
        } elseif (-not [string]::IsNullOrWhiteSpace($commandText)) {
            $lines.Add((_NormalizeCommandSentence $commandText.Trim())) | Out-Null
        }

        foreach ($usageLine in @(_BuildCommandUsageHelp -CommandText $commandText)) {
            if (-not [string]::IsNullOrWhiteSpace([string]$usageLine)) {
                $lines.Add([string]$usageLine) | Out-Null
            }
        }

        if (-not [string]::IsNullOrWhiteSpace($syntax)) {
            $lines.Add("Extra syntax note: $($syntax.Trim())") | Out-Null
        }

        if ($Command.PSObject.Properties['Values'] -and $null -ne $Command.Values) {
            $valueList = @($Command.Values)
            if ($valueList.Count -gt 0) {
                $lines.Add('Values:') | Out-Null
                foreach ($valueEntry in $valueList) {
                    if ($null -eq $valueEntry) { continue }
                    $valueName = ''
                    $valueDesc = ''
                    try { $valueName = [string]$valueEntry.Name } catch { $valueName = '' }
                    try { $valueDesc = [string]$valueEntry.Description } catch { $valueDesc = '' }

                    if ([string]::IsNullOrWhiteSpace($valueName) -and -not [string]::IsNullOrWhiteSpace($valueDesc)) {
                        $lines.Add(" - $($valueDesc.Trim())") | Out-Null
                    } elseif (-not [string]::IsNullOrWhiteSpace($valueName) -and -not [string]::IsNullOrWhiteSpace($valueDesc)) {
                        $lines.Add(" - $($valueName.Trim()): $($valueDesc.Trim())") | Out-Null
                    } elseif (-not [string]::IsNullOrWhiteSpace($valueName)) {
                        $lines.Add(" - $($valueName.Trim())") | Out-Null
                    }
                }
            }
        }

        if ($Command.PSObject.Properties['Examples'] -and $null -ne $Command.Examples) {
            $exampleList = @($Command.Examples | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
            if ($exampleList.Count -gt 0) {
                $lines.Add('Examples:') | Out-Null
                foreach ($example in $exampleList) {
                    $lines.Add(" - $([string]$example)".TrimEnd()) | Out-Null
                }
            }
        }

        if (-not [string]::IsNullOrWhiteSpace($notes)) {
            $lines.Add("Extra note: $($notes.Trim())") | Out-Null
        }

        if ($Command.PSObject.Properties['Deprecated'] -and [bool]$Command.Deprecated) {
            $lines.Add('Deprecated: this entry is kept for reference and may not work on the current branch.') | Out-Null
        }

        if ($Command.PSObject.Properties['Legacy'] -and [bool]$Command.Legacy) {
            $lines.Add('Legacy/undocumented: verify on your server branch before relying on it.') | Out-Null
        }

        if ($Command.PSObject.Properties['Category'] -and $Command.Category) {
            $lines.Add("Category: $([string]$Command.Category)") | Out-Null
        }

        return (($lines | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join [Environment]::NewLine).Trim()
    }

function Get-EccPreparedCommands {
    param([string]$CatalogPath,[hashtable]$Profile,[string]$GameName,$Operation,[string[]]$FallbackCatalogPaths)
    $Operation.Report('Reading command catalog')
    $catalog=$null
    if(-not [string]::IsNullOrWhiteSpace($CatalogPath) -and (Test-Path -LiteralPath $CatalogPath)){
        try{$catalog=Get-Content -LiteralPath $CatalogPath -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop}
        catch{throw "Could not read command catalog '$CatalogPath': $($_.Exception.Message)"}
    }
    $Operation.ThrowIfCancellationRequested()
    $entry=_FindCommandCatalogForGame -Catalog $catalog -GameName $GameName
    if($FallbackCatalogPaths){
        # Desktop installations may have a partial Classic catalog or only profile commands.
        # Keep user definitions ahead of packaged defaults. Never modify a user's catalog.
        $sources=[Collections.Generic.List[object]]::new()
        if($entry){$sources.Add($entry)}
        $custom=_BuildProfileCommandCatalogFallback -Profile $Profile
        if($custom){$sources.Add($custom)}
        foreach($path in $FallbackCatalogPaths){
            $Operation.ThrowIfCancellationRequested()
            if(!$path -or $path -eq $CatalogPath -or ![IO.File]::Exists($path)){continue}
            $data=ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($path)) -ErrorAction Stop
            $extra=_FindCommandCatalogForGame -Catalog $data -GameName $GameName
            if($extra){$sources.Add($extra)}
        }
        $labels=@{};$lines=@{}
        $merged=foreach($source in $sources){
            foreach($command in $source.Commands){
                if(!$command.Command -or !$command.Label){continue}
                $label=([string]$command.Label).Trim()
                $line=([string]$command.Command).Trim()
                if(!$labels.ContainsKey($label) -and !$lines.ContainsKey($line)){$command}
            }
            foreach($command in $source.Commands){
                $labels[([string]$command.Label).Trim()]=$true
                $lines[([string]$command.Command).Trim()]=$true
            }
        }
        $entry=@{Commands=@($merged)}
    }
    if(-not $entry -or -not $entry.Commands){$entry=_BuildProfileCommandCatalogFallback -Profile $Profile}
    if(-not $entry -or -not $entry.Commands){throw "No commands found for '$($Profile.GameName)' in the catalog or profile."}
    # A catalog or legacy save alias can still contain an explicit backup.
    # Filter the view only. The transport also refuses these commands.
    $sf=($GameName -eq 'Satisfactory' -or $Profile.KnownGame -eq 'Satisfactory' -or
        (!$Profile.KnownGame -and $Profile.Prefix -eq 'SF'))
    # Never populate the console with a preselected game slot or a template
    # placeholder. Operators can still type a name themselves.
    $commands=@($entry.Commands | Where-Object {
        $null -ne $_ -and
        [string]$_.Command -notmatch '(?:^|[;|\r\n])\s*/*\s*(?:api\s*[:\s]\s*)?(?:server\.)?backups?(?=[\s;|]|$)' -and
        (!$sf -or [string]$_.Command -notmatch '(?:^|[;|\r\n])\s*/*\s*(?:api\s*[:\s]\s*)?(?:server\.)?save(?:game)?(?=[\s;|]|$)')
    } | Sort-Object Category,Label)
    $rows=[Collections.Generic.List[object]]::new()
    for($i=0;$i -lt $commands.Count;$i++){
        $Operation.ThrowIfCancellationRequested()
        $command=$commands[$i]
        $rows.Add([pscustomobject]@{Label=[string]$command.Label;Command=[string]$command.Command;Category=$(if($command.Category){[string]$command.Category}else{'General'});Tooltip=(_BuildCommandTooltipText -Command $command)})
        $Operation.Report('Preparing command help',$i+1,$commands.Count)
    }
    return ,$rows.ToArray()
}

function Stop-EccCommandsRenderTimer {
    param($Timer,[hashtable]$Channel,[switch]$Force)
    if($Channel.TimerReleased){return}
    $now=[Diagnostics.Stopwatch]::GetTimestamp()
    if(-not $Force -and $Channel.TimerRetryAt -and $now -lt $Channel.TimerRetryAt){return}
    # Keep the timer/channel reachable after failed disposal. Subsequent ticks
    # retry release at most once per second; close gets one independent attempt.
    # Never replay row creation to repair a cleanup or diagnostic failure.
    try{$Timer.Stop()}catch{if(-not $Channel.CleanupError){$Channel.CleanupError=$_};if(-not $Channel.Error){$Channel.Error='Could not stop command rendering.'}}
    try{$Timer.Dispose();$Channel.TimerReleased=$true}catch{
        if(-not $Channel.CleanupError){$Channel.CleanupError=$_}
        if(-not $Channel.Error){$Channel.Error='Could not release the command render timer.'}
        $Channel.TimerRetryAt=$now+[Diagnostics.Stopwatch]::Frequency
    }
}

function Start-EccCommandsLoading {
    param([string]$CatalogPath,[hashtable]$Profile,[string]$GameName,[string]$Prefix,
        [Windows.Forms.Form]$Owner,[Windows.Forms.Control]$HostControl,[Windows.Forms.Label]$StatusLabel,[scriptblock]$AddRow)
    $channel=[hashtable]::Synchronized(@{Rows=$null;Rendered=$false;Error='';CleanupError=$null;TimerReleased=$false;Closed=$false})
    $profileCopy=@{};foreach($key in $Profile.Keys){$profileCopy[$key]=$Profile[$key]}
    $worker={
        param($Operation,$Arguments)
        try{
            Import-Module $Arguments.ModulePath
            $rows=Get-EccPreparedCommands -CatalogPath $Arguments.CatalogPath -Profile $Arguments.Profile -GameName $Arguments.GameName -Operation $Operation
            $Operation.Report('Building command list',0,$rows.Count)
            $Arguments.Channel.Rows=$rows
            while(-not $Arguments.Channel.Rendered){
                $Operation.ThrowIfCancellationRequested()
                if($Arguments.Channel.Closed){throw [OperationCanceledException]::new('Commands window closed.')}
                if($Arguments.Channel.Error){throw $Arguments.Channel.Error}
                Start-Sleep -Milliseconds 40
            }
            # An acknowledgement never overrides a concurrently closed/failed
            # channel. It means managed insertion/layout returned, not native paint.
            $Operation.ThrowIfCancellationRequested()
            if($Arguments.Channel.Closed){throw [OperationCanceledException]::new('Commands window closed.')}
            if($Arguments.Channel.Error){throw $Arguments.Channel.Error}
            @{Success=$true;Message="$($rows.Count) commands ready."}
        }finally{$Arguments.Channel.Rows=$null}
    }
    $complete={param($snapshot,$data)
        $StatusLabel.Text=if($snapshot.State -eq 'Succeeded'){$snapshot.Message}else{"$($snapshot.State): $($snapshot.Message)"}
        if($snapshot.State -eq 'Failed'){$StatusLabel.ForeColor=[Drawing.Color]::Tomato}
    }.GetNewClosure()
    $admission=Start-EccOperation -Name "Load commands - $($Profile.GameName)" -ResourceKey "commands-load:$Prefix" -Worker $worker -Arguments @{
        ModulePath=$PSCommandPath;CatalogPath=$CatalogPath;Profile=$profileCopy;GameName=$GameName;Channel=$channel
    } -CanCancel -Owner $Owner -OnCompleted $complete
    if(-not $admission.Accepted){$StatusLabel.Text=$admission.Reason;return}
    $operation=$admission.Operation
    $cancelCommand=Get-Command Request-EccOperationCancel -CommandType Function
    # GetNewClosure runs in a dynamic module. Capture this private command object,
    # just like cancellation, so deferred Tick/FormClosed never resolve it by name
    # from the caller's scope after this factory has returned.
    $stopRenderTimer=Get-Command Stop-EccCommandsRenderTimer -CommandType Function
    $cursor=@{Index=0}
    $timer=[Windows.Forms.Timer]::new();$timer.Interval=25
    $timer.Add_Tick({
        if($Owner.IsDisposed){$channel.Closed=$true}
        if($channel.Error -or $channel.Closed -or $operation.Snapshot().State -notin @('Queued','Running')){& $stopRenderTimer $timer $channel;return}
        $rows=$channel.Rows
        if($null -eq $rows){$StatusLabel.Text=$operation.Snapshot().Stage;return}
        $span=if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::Begin('ui:command-list-batch','Commands:RenderBatch',$operation.DiagnosticParentId)}else{$null}
        $clock=[Diagnostics.Stopwatch]::StartNew();$count=0;$layoutAttempted=$false;$failureType=$null
        try{
            # Suspend can fail after changing native state; its matching resume is
            # attempted independently. No layout/cleanup error may strand REC or
            # certify the waiting worker before finalization has actually returned.
            $layoutAttempted=$true;$HostControl.SuspendLayout()
            # Limit both rows and time. Native controls are created only on the UI thread.
            while(-not $channel.Closed -and $cursor.Index -lt $rows.Count -and $count -lt 4 -and $clock.ElapsedMilliseconds -lt 8){
                & $AddRow $rows[$cursor.Index]
                $cursor.Index++;$count++
            }
            if(-not $channel.Closed){
                $operation.Report('Building command list',$cursor.Index,$rows.Count)
                $StatusLabel.Text="Building commands: $($cursor.Index)/$($rows.Count)"
            }
        }catch{$failureType=$_.Exception.GetBaseException().GetType().FullName;if(-not $channel.Error){$channel.Error="Could not build command list: $($_.Exception.Message)"}}
        finally{
            try{
                if($layoutAttempted){
                    try{$HostControl.ResumeLayout($false)}catch{
                        if(-not $channel.CleanupError){$channel.CleanupError=$_}
                        if(-not $channel.Error){$failureType=$_.Exception.GetBaseException().GetType().FullName;$channel.Error="Could not resume command layout: $($_.Exception.Message)"}
                    }
                }
                if($Owner.IsDisposed){$channel.Closed=$true}
                if($cursor.Index -ge $rows.Count -and -not $channel.Error -and -not $channel.Closed){
                    try{$operation.Report('Finishing command layout');$HostControl.PerformLayout()}
                    catch{$failureType=$_.Exception.GetBaseException().GetType().FullName;$channel.Error="Could not finish command layout: $($_.Exception.Message)"}
                }
                if($channel.Error -or $channel.Closed -or $cursor.Index -ge $rows.Count){
                    # Stop and Dispose are separate attempts. A failed release is
                    # retained on the channel/owner close hook, never called freed.
                    & $stopRenderTimer $timer $channel
                    if(-not $failureType -and $channel.CleanupError){$failureType=$channel.CleanupError.Exception.GetBaseException().GetType().FullName}
                }
                # The worker owns the channel error. Classify this batch once
                # before End even if optional exception publication itself fails.
                if($channel.Error -and $span){
                    $span.Outcome='exception'
                    try{[Ecc.Diagnostics]::Error($span,$failureType,$null)}catch{}
                }elseif($channel.Closed -and $span){$span.Outcome='closed'}
            }finally{
                if('Ecc.Diagnostics' -as [type]){[Ecc.Diagnostics]::End($span)}
            }
        }
        if($cursor.Index -ge $rows.Count -and -not $channel.Error -and -not $channel.Closed){$channel.Rendered=$true}
    }.GetNewClosure())
    $Owner.Add_FormClosed({
        $channel.Closed=$true
        try{[void](& $cancelCommand -Id $operation.Id)}finally{& $stopRenderTimer $timer $channel -Force;$channel.Rows=$null}
    }.GetNewClosure())
    $timer.Start()
}

function Start-EccCommandWork {
    param([ValidateSet('Send','Telnet','Rcon','Api','StdIn','Pid','Players')][string]$Action='Send',
        [string]$ModulesDir,[hashtable]$SharedState,[string]$Prefix,[string]$GameName,[string]$CommandText,
        [bool]$ForceRest,[bool]$ForceApi,[bool]$VerboseDebug,[scriptblock]$OnComplete,[Windows.Forms.Control]$Owner,[string[]]$LogPaths=@())
    if($SharedState.ProfileStoreBusy){
        $rejected=[Ecc.OperationAdmission]::new();$rejected.Reason='ECC is updating profiles. Retry the command when that operation finishes.'
        $SharedState.EccOperations.View.SetNotice($rejected.Reason)
        if($SharedState.LogQueue){$SharedState.LogQueue.Enqueue('[WARN][Commands] '+$rejected.Reason)}
        return $rejected
    }
    $pinProfile=if($SharedState.Profiles){$SharedState.Profiles[$Prefix]}
    $pinEntry=if($SharedState.RunningServers){$SharedState.RunningServers[$Prefix]}
    $pin=@{Profile=$pinProfile;Entry=$pinEntry;Started=$pinEntry.StartTime;ProcessId=$pinEntry.Pid}
    $worker={
        param($Operation,$Arguments)
        $commandClock=[Diagnostics.Stopwatch]::StartNew()
        $Operation.TraceDecision('command-worker-start',1)
        try{
        $Operation.Report('Preparing command connection')
        $Operation.ThrowIfCancellationRequested()
        Import-Module (Join-Path $Arguments.ModulesDir 'Logging.psm1') -Force
        Import-Module (Join-Path $Arguments.ModulesDir 'ProfileManager.psm1') -Force
        Import-Module (Join-Path $Arguments.ModulesDir 'ServerManager.psm1') -Force
        Initialize-ServerManager -SharedState $Arguments.SharedState
        $Operation.TraceDecision('command-modules-ready',1)
        $Operation.TraceDecision(('command-action-'+$Arguments.Action.ToLowerInvariant()),1)
        $Operation.ThrowIfCancellationRequested()
        $Operation.Report("Waiting for $($Arguments.Action) response from $($Arguments.GameName)")
        $shared=$Arguments.SharedState
        $target=$Arguments.Pin
        $entry=if($shared.RunningServers){$shared.RunningServers[$Arguments.Prefix]}
        $currentProfile=if($shared.Profiles){$shared.Profiles[$Arguments.Prefix]}
        if($shared.ProfileStoreBusy -or ![object]::ReferenceEquals($target.Profile,$currentProfile) -or
           ![object]::ReferenceEquals($target.Entry,$entry) -or $target.Started -ne $entry.StartTime -or $target.ProcessId -ne $entry.Pid){
            return @{Success=$false;Message='The selected server changed. No command sent.';Debug=@()}
        }
        $resultData=switch($Arguments.Action){
            Send {Invoke-ServerCommandText -Prefix $Arguments.Prefix -Command $Arguments.CommandText -ForceRest:$Arguments.ForceRest -ForceSatisfactoryApi:$Arguments.ForceApi -VerboseDebug:$Arguments.VerboseDebug -SharedState $Arguments.SharedState -OperationContext $Operation}
            Telnet {Test-TelnetConnection -Prefix $Arguments.Prefix -VerboseDebug:$Arguments.VerboseDebug -SharedState $Arguments.SharedState -OperationContext $Operation}
            Rcon {Test-RconConnection -Prefix $Arguments.Prefix -VerboseDebug:$Arguments.VerboseDebug -SharedState $Arguments.SharedState -OperationContext $Operation}
            Api {Test-SatisfactoryApiConnection -Prefix $Arguments.Prefix -VerboseDebug:$Arguments.VerboseDebug -SharedState $Arguments.SharedState -OperationContext $Operation}
            StdIn {Test-StdInConnection -Prefix $Arguments.Prefix -VerboseDebug:$Arguments.VerboseDebug -SharedState $Arguments.SharedState -OperationContext $Operation}
            Pid {
                $status=Get-ServerStatus -Prefix $Arguments.Prefix
                if($status.Running){@{Success=$true;Message="[PID] $($Arguments.GameName): $($status.Pid)";Debug=@()}}
                else{@{Success=$false;Message="[OFFLINE] $($Arguments.GameName) is not running.";Debug=@()}}
            }
            Players {
                $shared=$Arguments.SharedState
                $id=[guid]::NewGuid().ToString('N')
                $session=$shared.RunningServers[$Arguments.Prefix].StartTime
                $request=@{Source='UI';RequestedAt=Get-Date;RequestId=$id;SessionStart=$session}
                if($shared.PlayersRequests){$shared.PlayersRequests[$Arguments.Prefix]=$request}
                try{
                $result=Invoke-ProfileCommand -Prefix $Arguments.Prefix -CommandName 'players' -SharedState $shared -OperationContext $Operation -PlayerRequest $request
                $ready=$false;$names=@()
                if($result.Success -and $shared.LatestPlayers){
                    $Operation.TraceDecision('command-player-wait-start',1)
                    $Operation.Report('Waiting for online-player response')
                    for($i=0;$i -lt 25;$i++){
                        $Operation.ThrowIfCancellationRequested()
                        # The log parser removes a completed request after publishing its receipt.
                        # A different pending request still supersedes this one.
                        $pending=$shared.PlayersRequests[$Arguments.Prefix]
                        if(![object]::ReferenceEquals($entry,$shared.RunningServers[$Arguments.Prefix]) -or
                           ($null -ne $pending -and ![object]::ReferenceEquals($request,$pending))){break}
                        $owner=$shared.PlayerObservationHealth[$Arguments.Prefix]
                        $receipt=$owner.Receipt
                        if($session -and $receipt.RequestId -eq $id -and $receipt.At -ge $request.RequestedAt -and
                           $shared.RunningServers[$Arguments.Prefix].StartTime -eq $session){
                            $names=@($shared.LatestPlayers[$Arguments.Prefix])
                            $pending=$shared.PlayersRequests[$Arguments.Prefix]
                            $ready=$names.Count -eq $receipt.Count -and [object]::ReferenceEquals($owner.Receipt,$receipt) -and
                                [object]::ReferenceEquals($entry,$shared.RunningServers[$Arguments.Prefix]) -and
                                ($null -eq $pending -or [object]::ReferenceEquals($request,$pending))
                            if($ready){break}
                            $names=@()
                        }
                        if($null -eq $pending){break}
                        Start-Sleep -Milliseconds 200
                    }
                }
                if($ready){$Operation.TraceDecision('command-player-response-ready',$names.Count)}
                elseif($result.Success -and $shared.LatestPlayers){$Operation.TraceDecision('command-player-wait-expired',1)}
                else{$Operation.TraceDecision('command-player-response-unavailable',1)}
                # Retained text and historical tails cannot answer this request.
                @{Success=[bool]$result.Success;Message=[string]$result.Message;Debug=@();
                  SharedCaptureReady=$ready;LatestPlayers=$names;RequestId=$id;SessionStart=$session}
                }finally{
                    if($shared.PlayersRequests -and [object]::ReferenceEquals($request,$shared.PlayersRequests[$Arguments.Prefix])){
                        $shared.PlayersRequests.Remove($Arguments.Prefix)
                    }
                }
            }
        }
        if($Arguments.Action -notin @('Send','StdIn')){$Operation.ThrowIfCancellationRequested()}
        $Operation.TraceDecision($(if($resultData -and $resultData.Success){'command-result-success'}else{'command-result-failed'}),1)
        return $resultData
        }catch{$Operation.TraceDecision($(if($Operation.IsCancellationRequested){'command-worker-cancelled'}else{'command-worker-threw'}),1);throw}
        finally{$Operation.TraceDecision('command-worker-ms',$commandClock.ElapsedMilliseconds)}
    }
    $completion={param($snapshot,$data)
        $result=if($null -ne $data){$data}else{@{Success=$false;Message=$snapshot.Message;Debug=@()}}
        $currentProfile=if($SharedState.Profiles){$SharedState.Profiles[$Prefix]}
        $entry=if($SharedState.RunningServers){$SharedState.RunningServers[$Prefix]}
        if(![object]::ReferenceEquals($pin.Profile,$currentProfile) -or ![object]::ReferenceEquals($pin.Entry,$entry) -or
           $pin.Started -ne $entry.StartTime -or $pin.ProcessId -ne $entry.Pid){
            $result=@{Success=$false;Message='The selected server changed. Result discarded. Check server output before retrying.';Debug=@()}
        }
        & $OnComplete $result
    }.GetNewClosure()
    Start-EccOperation -Name "$Action command - $GameName" -ResourceKey ('server:'+$Prefix.ToUpperInvariant()) -Worker $worker -Arguments @{
        ModulesDir=$ModulesDir;SharedState=$SharedState;Prefix=$Prefix;GameName=$GameName;Action=$Action;Pin=$pin;
        CommandText=$CommandText;ForceRest=$ForceRest;ForceApi=$ForceApi;VerboseDebug=$VerboseDebug;LogPaths=$LogPaths
    } -CanCancel:($Action -notin @('Send','StdIn')) -OnCompleted $completion -Owner $Owner
}
Export-ModuleMember -Function Get-EccPreparedCommands,Start-EccCommandsLoading,Start-EccCommandWork


if($script:eccModuleProbe){& $script:eccModuleProbe 'Import.Commands' $script:eccImportClock $false}
