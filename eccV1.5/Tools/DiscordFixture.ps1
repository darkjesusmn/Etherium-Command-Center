# Substitute for _DiscordRequest only in the disposable smoke-test module.
function _DiscordRequest {
    param($Path,$Token,$Body,$Method,$TimeoutMs,$PollOutcome,[switch]$AttachPatch)
    if($Token -ne 'ECC-SYNTHETIC-ONLY-000000'){throw 'Unexpected fixture credential'}
    $PollOutcome.outcome='returned'
    $PollOutcome.statusCode=200
    $bot=@{id='100000000000000001';username='TestBot';bot=$true}
    if($Path -eq '/users/@me'){return (ConvertTo-Json $bot -Compress)}
    $channel=if($Path.StartsWith('/channels/200000000000000007/')){'200000000000000007'}else{'200000000000000002'}
    if(!$Path.StartsWith("/channels/$channel/messages")){throw 'Unexpected destination'}
    function Row($id,$author,$text){
        @{id=[string]$id;channel_id=$channel;timestamp=[datetime]::UtcNow.ToString('o');author=$author;content=$text}
    }
    $sender=@{id='300000000000000003';username='Fixture';bot=$false}
    $other=@{id='400000000000000004';username='Denied';bot=$false}
    if($Method -eq 'POST'){
        $request=ConvertFrom-Json -InputObject $Body
        if($null -eq $request.allowed_mentions.parse -or $request.allowed_mentions.parse.Count){throw 'Unexpected mentions'}
        $script:outgoing++
        if($channel -eq '200000000000000002' -and ([string]$request.content).Contains('[STARTING]')){$script:fixtureStarted=$true}
        if($request.content -eq '[BOT] second channel'){$script:simulateOutage=$true}
        $sent=Row (100+$script:outgoing) $bot $request.content
        if($request.embeds){
            if(!$AttachPatch -or $request.attachments[0].filename -ne 'patchy.png'){throw 'Missing artwork'}
            $sent.embeds=$request.embeds
        }
        return (ConvertTo-Json -InputObject $sent -Depth 8 -Compress)
    }
    if($channel -eq '200000000000000007'){
        if($Path -notlike '*&after=*'){$rows=@((Row 11 $sender 'ask'))}
        elseif($Path.EndsWith('&after=11')){
            $rows=@((Row 12 $sender '!FIX start'),(Row 13 $sender 'ask'),(Row 14 $sender 'hello'))
        }elseif($Path.EndsWith('&after=14') -and $script:simulateOutage){
            $rows=@((Row 15 $sender 'ask again'))
        }else{$rows=@()}
        return (ConvertTo-Json -InputObject $rows -Depth 5 -Compress)
    }
    if($Path -notlike '*&after=*'){
        $rows=@((Row 1 $sender '!FIX start'))
    }elseif($Path.EndsWith('&after=1')){
        $rows=@((Row 2 $other '!FIX start'),(Row 3 $sender 'hello'),(Row 4 $sender '!FIX start'))
    }elseif($Path.EndsWith('&after=4') -and $script:fixtureStarted){
        $rows=@((Row 5 $sender '!FIX stop'))
    }else{$rows=@()}
    ConvertTo-Json -InputObject $rows -Depth 5 -Compress
}

