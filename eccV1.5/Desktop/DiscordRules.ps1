# Resolution never calls a game or posts a message. DiscordListener owns the
# existing command grammar and per-profile cooldowns in this persistent worker.
$script:desktopDiscordReplyUntil=@{}
$script:desktopDiscordSeen=@{}
$script:desktopDiscordRecent=[Collections.Generic.Queue[string]]::new()

function Get-DesktopDiscordRoute($settings,[string]$channel){
    # Older settings only approved automation in the original channel.
    if(!$settings.channels){
        if($channel -ceq [string]$settings.channelId){return @{commands=$true;replies=$true}}
        return
    }
    foreach($route in $settings.channels){
        if($route.id -is [string] -and $route.id -ceq $channel){return $route}
    }
}

function Expand-DesktopDiscordText([string]$text,$tokens){
    [regex]::Replace($text,'(?i)\{(user|channel|prefix|server|bot)\}',{
        param($match)
        return $tokens[$match.Groups[1].Value]
    }).Trim()
}

function Expand-DesktopDiscordEmbed($embed,$tokens){
    if(!$embed){return}
    $result=@{color=$embed.color;image=$embed.image;thumbnail=$embed.thumbnail}
    foreach($key in 'title','description','footer'){
        $result[$key]=Expand-DesktopDiscordText $embed.$key $tokens
    }
    $result.fields=@(foreach($field in $embed.fields){
        @{
            name=(Expand-DesktopDiscordText $field.name $tokens)
            value=(Expand-DesktopDiscordText $field.value $tokens)
            inline=($field.inline -is [bool] -and $field.inline)
        }
    })
    $result
}

function New-DesktopDiscordRuleIndex($settings){
    # Compile once per policy in the worker. Retain original positions so an
    # earlier "contains" still wins over an exact match and vice versa.
    $index=@{
        exact=[Collections.Generic.Dictionary[string,object]]::new([StringComparer]::OrdinalIgnoreCase)
        contains=[Collections.Generic.List[object]]::new()
    }
    $ids=@{}
    $position=0
    foreach($rule in $settings.replies){
        if(!$rule.id){continue}
        $ids[[string]$rule.id]=$true
        if($rule.enabled -isnot [bool] -or !$rule.enabled){continue}
        $trigger=([string]$rule.trigger).Trim()
        if(!$trigger){continue}
        $entry=@{position=$position;trigger=$trigger;rule=$rule}
        $position++
        if($rule.match -eq 'exact'){
            if(!$index.exact.ContainsKey($trigger)){$index.exact[$trigger]=[Collections.Generic.List[object]]::new()}
            $index.exact[$trigger].Add($entry)
        }elseif($rule.match -eq 'contains'){
            $index.contains.Add($entry)
        }
    }
    # Keep cooldowns across edits, but deleted rules cannot consume slots.
    $now=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()
    foreach($key in @($script:desktopDiscordReplyUntil.Keys)){
        $channel,$id=$key.Split('|')
        if(!$ids.ContainsKey($id) -or $script:desktopDiscordReplyUntil[$key] -le $now -or !(Get-DesktopDiscordRoute $settings $channel)){
            $script:desktopDiscordReplyUntil.Remove($key)
        }
    }
    return $index
}

function Find-DesktopDiscordRule($index,[string]$content,[string]$channel,$roles,$lookup=$null){
    $best=$null
    foreach($mode in 'exact','contains'){
        if($mode -eq 'exact'){$entries=$index.exact[$content]}else{$entries=$index.contains}
        foreach($entry in $entries){
            if($best -and $entry.position -ge $best.position){break}
            if($mode -eq 'contains' -and $content.IndexOf($entry.trigger,[StringComparison]::OrdinalIgnoreCase) -lt 0){continue}
            $rule=$entry.rule
            if($rule.channelId -and $rule.channelId -cne $channel){continue}
            if($rule.roleIds.Count -and !$lookup){
                $allowed=$false
                foreach($role in $roles){
                    if($role -is [string] -and $rule.roleIds -ccontains $role){$allowed=$true;break}
                }
                if(!$allowed){continue}
            }
            $best=$entry
            break
        }
    }
    # Defer membership work until the earliest candidate needs it. Re-run the
    # ordered match with verified roles (or none) so a public fallback can win.
    if($lookup -and $best.rule.roleIds.Count){
        $verified=@(& $lookup)
        return Find-DesktopDiscordRule $index $content $channel $verified
    }
    return $best.rule
}

function Resolve-DesktopDiscordMessage($message,$settings,$profiles,[string]$botId,$index=$null,$lookup=$null){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    if(!$message -or !$settings -or $message.bot -or $message.own -or $message.history -or $message.webhook){return}
    $user=[string]$message.authorId
    $channel=[string]$message.channelId
    $id=[string]$message.id
    if($user -notmatch '\A[0-9]{1,20}\z' -or $user -eq $botId -or $botId -notmatch '\A[0-9]{1,20}\z' -or
       $channel -notmatch '\A[0-9]{1,20}\z' -or
       $id -notmatch '\A[0-9]{1,20}\z' -or $script:desktopDiscordSeen.ContainsKey($id)){return}
    $route=Get-DesktopDiscordRoute $settings $channel
    if(!$route){return}
    $now=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()
    if($message.time -isnot [long] -or $message.time -lt ($now-60000) -or $message.time -gt ($now+5000)){return}
    $content=([string]$message.text).Trim()
    if(!$content -or $content.Length -gt 4000){return}
    $script:desktopDiscordSeen[$id]=$true
    $script:desktopDiscordRecent.Enqueue($id)
    if($script:desktopDiscordRecent.Count -gt 8192){$script:desktopDiscordSeen.Remove($script:desktopDiscordRecent.Dequeue())}

    $mark=[string]$settings.commandPrefix
    if([string]::IsNullOrWhiteSpace($mark)){$mark='!'}
    if($content.StartsWith($mark,[StringComparison]::OrdinalIgnoreCase)){
        # Denied and malformed commands never fall through to chat replies.
        if($route.commands -isnot [bool] -or !$route.commands -or
            $settings.commandsEnabled -isnot [bool] -or !$settings.commandsEnabled -or
            $settings.allowedUsers -cnotcontains $user -or $content -match '[\x00-\x1f]'){return}
        $parsed=& $discordModule {param($line,$prefix) _ParseCommand -Content $line -BotPrefix $prefix -ExplainAmbiguity} $content $mark
        if(!$parsed){return}
        if($parsed.Ambiguous){
            return @{kind='reply';template='help';text="No command sent. Use $($mark)PREFIX command with a space so ECC can identify the server."}
        }
        $cmd=$parsed.Command
        $key=$parsed.GamePrefix
        if(!$parsed.Global -and $settings.aliases -and $settings.aliases.$key){
            $alias=$settings.aliases.$key.$cmd
            if($alias -cin 'status','players'){$cmd=$alias}
        }
        $allowed=@('status','players','start','stop','restart','save','info','version' | Where-Object {
            $settings.allowedCommands -ccontains $_ -and ($settings.available -or $_ -notin 'info','version')
        })
        if($parsed.Global){
            if($cmd -notin 'commands','help'){return}
            $key='__ECC_GLOBAL__'
        }elseif(($null -ne $settings.available -and $settings.available.$key -cnotcontains $cmd) -or $allowed -cnotcontains $cmd -or $settings.prefixes -cnotcontains $key -or !$profiles.ContainsKey($key) -or
            ($route.prefixes -and $route.prefixes -cnotcontains $key)){
            return
        }
        $remaining=& $discordModule {
            param($key,$cmd)
            $cooldown=_CheckCooldown -GamePrefix $key -CmdName $cmd
            if($cooldown.OnCooldown){return $cooldown.Remaining}
            _SetCooldown -GamePrefix $key -CmdName $cmd
            return 0
        } $key $cmd
        if($remaining -gt 0){
            $label=if($parsed.Global){$cmd}else{"$key $cmd"}
            return @{kind='reply';template='cooldown';text="$label is on cooldown. Try again in $remaining s."}
        }
        if(!$parsed.Global){return @{kind='command';prefix=$key;command=$cmd;requester=[string]$message.author}}
        $targets=@($settings.prefixes | Where-Object {$_ -cmatch '\A[A-Z0-9_-]{1,32}\z' -and $profiles.ContainsKey($_) -and
            (!$route.prefixes -or $route.prefixes -ccontains $_)})
        $text="Use $($mark)PREFIX command with a space. $($mark)Commands lists approved actions."
        if($cmd -eq 'help'){$text+=' Commands ignore case. RECEIVED acknowledges your request. Wait for the final result before retrying.'}
        $lines=@(foreach($target in $targets){
            $names=@($allowed | Where-Object {$null -eq $settings.available -or $settings.available.$target -ccontains $_})
            if($settings.aliases -and $settings.aliases.$target){
                foreach($pair in $settings.aliases.$target.PSObject.Properties){
                    if($pair.Value -cin $names -and $pair.Name -cmatch '^[a-z]{1,32}$'){$names+=$pair.Name}
                }
            }
            if($names.Count){"$mark$target "+($names -join ', ')}
        })
        if(!$lines.Count){$text+=' No server commands are enabled.'}
        else{$text+="`n"+($lines -join "`n")}
        if($text.Length -gt 2000){$text=$text.Substring(0,1997)+'...'}
        return @{kind='reply';template='help';text=$text}
    }

    # One response per message. Both matching modes treat triggers literally.
    if($route.replies -isnot [bool] -or !$route.replies){return}
    if(!$index){$index=New-DesktopDiscordRuleIndex $settings}
    if($null -ne $message.roles){$lookup=$null}
    $rule=Find-DesktopDiscordRule $index $content $channel $message.roles $lookup
    if($rule){
        $bucket=$channel+'|'+[string]$rule.id
        if($script:desktopDiscordReplyUntil[$bucket] -gt $now){return}
        $tokens=@{user=[string]$message.author;channel=$channel;prefix=$mark;server=[string]$message.guildId;bot='ECC'}
        $answer=Expand-DesktopDiscordText $rule.response $tokens
        $embed=Expand-DesktopDiscordEmbed $rule.embed $tokens
        $ai=$rule.ai -is [bool] -and $rule.ai
        if((!$answer -and !$embed -and !$ai) -or $answer.Length -gt 2000){return}
        # At most eight approved channels times 1,000 rule IDs per policy.
        if($script:desktopDiscordReplyUntil.Count -ge 8000 -and !$script:desktopDiscordReplyUntil.ContainsKey($bucket)){return}
        $script:desktopDiscordReplyUntil[$bucket]=$now+1000*[Math]::Min(86400,[Math]::Max(1,[int]$rule.cooldown))
        $action=@{kind='reply';text=$answer}
        if($embed){$action.embed=$embed}
        if($ai){$action.kind='ai';$action.prompt=$content}
        return $action
    }

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'Resolve-DesktopDiscordMessage' $eccSpan $eccFailed}
    }
}
