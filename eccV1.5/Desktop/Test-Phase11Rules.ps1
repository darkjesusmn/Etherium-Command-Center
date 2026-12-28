# Run from PowerShell 7. The real Discord worker uses Windows PowerShell 5.1.
param([switch]$Worker)
$ErrorActionPreference='Stop'
if($PSScriptRoot.StartsWith('\')){throw 'Run from the local desktop checkout.'}
if($Worker){
    . "$PSScriptRoot/WorkerTiming.ps1"
    . "$PSScriptRoot/DiscordRules.ps1"
    $rules=@(foreach($i in 1..1000){
        @{id=[guid]::NewGuid().ToString();enabled=$true;trigger=('rule-{0:D4}' -f $i)
          match=if($i%2){'exact'}else{'contains'};response="ok-$i";cooldown=3600}
    })
    $settings=@{channelId='1';commandPrefix='!';replies=$rules}
    $index=New-DesktopDiscordRuleIndex $settings
    $msg=@{id='0';channelId='1';authorId='2';text='rule-0001';time=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()}
    foreach($field in 'bot','webhook','history','own'){
        $msg[$field]=$true
        if(Resolve-DesktopDiscordMessage $msg $settings @{} '3' $index){throw 'Reply loop'}
        $msg.Remove($field)
    }
    $msg.authorId='3'
    if(Resolve-DesktopDiscordMessage $msg $settings @{} '3' $index){throw 'Own author'}
    $msg.authorId='2'
    $times=[Collections.Generic.List[double]]::new()
    $span=[Diagnostics.Stopwatch]::StartNew()
    foreach($n in 1..3000){
        $i=1+($n-1)%1000
        $msg.id=[string]$n
        $msg.time=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()
        $msg.text=if($n -gt 2000){'unmatched'}else{'RULE-{0:D4}' -f $i}
        $clock=[Diagnostics.Stopwatch]::StartNew()
        $result=Resolve-DesktopDiscordMessage $msg $settings @{} '3' $index
        $times.Add($clock.Elapsed.TotalMilliseconds)
        if($n -le 1000 -and $result.text -cne "ok-$i" -or $n -gt 1000 -and $result){throw "Unexpected match at $n"}
    }
    $span.Stop()
    if($script:desktopDiscordReplyUntil.Count -ne 1000 -or $script:eccWork.Count -ne 1 -or
       $script:eccWork['Resolve-DesktopDiscordMessage'].errors){throw 'Incorrect cooldown or span accounting'}
    $script:desktopDiscordReplyUntil.Clear()
    $msg.id='1';$msg.text='rule-0001'
    if(Resolve-DesktopDiscordMessage $msg $settings @{} '3' $index){throw 'Repeated message ID'}
    $settings.channels=@(@{id='1';replies=$true},@{id='4';replies=$true},@{id='5';replies=$false})
    $rule=$rules[0]
    $rule.match='contains';$rule.trigger='a.*';$rule.response='{user} {channel} {bot}'
    $rule.embed=@{title='{channel}';fields=@(@{name='{prefix}';value='{user}';inline=$true})}
    $settings.replies=@($rule)
    $index=New-DesktopDiscordRuleIndex $settings
    $msg.author='Tester {bot}'
    $msg.time=[DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds()
    $nextId=3000
    foreach($case in @(
        @('1','abc'),@('1','!a.*'),@('5','a.*'),@('6','a.*')
    )){
        $msg.id=[string](++$nextId)
        $msg.channelId,$msg.text=$case
        if(Resolve-DesktopDiscordMessage $msg $settings @{} '3' $index){throw 'Literal, command or route guard'}
    }
    $msg.text='literal A.* match'
    foreach($channel in '1','4'){
        $msg.id=[string](++$nextId)
        $msg.channelId=$channel
        $result=Resolve-DesktopDiscordMessage $msg $settings @{} '3' $index
        if($result.text -cne "Tester {bot} $channel ECC" -or $result.embed.title -cne $channel -or
           $result.embed.fields[0].name -cne '!' -or $result.embed.fields[0].value -cne 'Tester {bot}' -or
           !$result.embed.fields[0].inline){throw 'Per-channel reply or embed expansion'}
    }
    $settings.channels=@($settings.channels[0])
    $index=New-DesktopDiscordRuleIndex $settings
    if($script:desktopDiscordReplyUntil.Count -ne 1 -or !$script:desktopDiscordReplyUntil.ContainsKey("1|$($rule.id)")){throw 'Removed channel cooldown'}
    $settings.replies=@()
    $index=New-DesktopDiscordRuleIndex $settings
    if($script:desktopDiscordReplyUntil.Count){throw 'Deleted rule cooldown'}
    'PASS - literal triggers, command exclusion, channel routing, single-pass embed tokens and cooldown cleanup.'
    $times.Sort()
    'PASS - 3000 worker evaluations, 500 exact and 500 contains, cooldowns, duplicate and loop guards. Total {0:F1} ms, p50 {1:F3}, p95 {2:F3}, max {3:F3} ms.' -f $span.Elapsed.TotalMilliseconds,$times[1499],$times[2849],$times[2999]
    return
}
$root=Split-Path $PSScriptRoot
$test=Join-Path $PSScriptRoot ('Host/obj/phaseH/rules/'+[guid]::NewGuid().ToString('N').Substring(0,8))
$hostPath=Join-Path $test 'Desktop/Host'
$fixture=Join-Path $test 'Fixture'
New-Item -Type Directory -Path $hostPath,"$test/Modules","$test/Tools","$test/tmp","$fixture/Desktop","$fixture/Modules" | Out-Null
Copy-Item "$root/Tools/EccUpdate*.ps1" "$test/Tools"
New-Item -ItemType File -Path "$fixture/rules.fixture" | Out-Null
Copy-Item "$PSScriptRoot/Host/*.cs","$PSScriptRoot/Host/Ecc.Desktop.csproj","$PSScriptRoot/Host/Ecc.UpdateFiles.txt","$PSScriptRoot/Test-Phase11Rules.cs" $hostPath
Copy-Item "$PSScriptRoot/Ecc.Version.props" (Split-Path $hostPath)
Copy-Item "$root/Modules/PerformanceCounterReader.cs","$root/Modules/BoundedLogReader.cs" "$test/Modules"
Copy-Item "$PSScriptRoot/DiscordBridge.ps1","$PSScriptRoot/DiscordRules.ps1","$PSScriptRoot/WorkerTiming.ps1" "$fixture/Desktop"
# The fixture module has no HTTP client, network calls, profile data or sender.
Set-Content "$fixture/Modules/DiscordListener.psm1" -Encoding UTF8 -Value @'
function Initialize-DiscordListener($State){}
$script:memberCalls=0
function _DiscordRequest($Path,$Token,$TimeoutMs,$PollOutcome){
    if($Path -eq '/channels/200000000000000002'){
        $PollOutcome.outcome='returned'
        return '{"id":"200000000000000002","guild_id":"600000000000000006"}'
    }
    if($Path -match '^/guilds/600000000000000006/members/(30000000000000000[3-6])$'){
        $who=$Matches[1]
        $script:memberCalls++
        if($TimeoutMs -gt 1500){throw 'Unbounded lookup'}
        if($who -eq '300000000000000005'){
            $PollOutcome.statusCode=429
            $PollOutcome.retryAfter=60
            return
        }
        $PollOutcome.outcome='returned'
        if($script:memberCalls -eq 1){return '{"user":{"id":"300000000000000003"},"roles":[]}'}
        if($who -eq '300000000000000004'){$who='300000000000000003'}
        return '{"user":{"id":"'+$who+'"},"roles":["500000000000000005"]}'
    }
    if($Path -ne '/users/@me'){throw 'Unexpected endpoint'}
    $PollOutcome.outcome='returned'
    '{"id":"100000000000000001","username":"Fixture","bot":true}'
}
function _GetNewMessages($Token,$ChannelId,$AfterMessageId,$TimeoutMs,$Outcome){
    $Outcome.outcome='messages'
    $n=1+[int]$AfterMessageId
    if($n -gt 1006){
        if($script:memberCalls -ne 5){throw 'Expected exactly five scoped membership checks'}
        $Outcome.outcome='empty'
        return
    }
    if($n -ge 7){
        foreach($id in ($n+9)..$n){
            $i=if($id -le 1001){$id-2}else{@(997,998,999,998,999)[$id-1002]}
            $row=@{id=[string]$id;channel_id=$ChannelId;timestamp=[DateTimeOffset]::UtcNow.ToString('o')
                   author=@{id='300000000000000003';username='Fixture'};content=('rule-{0:D4}' -f $i)}
            switch($id){
                999 {$row.author.id='300000000000000004';$row.author.username='Wrong member'}
                1000 {$row.author.id='300000000000000005'}
                1001 {$row.author.id='300000000000000006'}
                1002 {$row.member=@{roles=@('500000000000000005')}}
                1003 {$row.member=@{roles=@()}}
                1004 {$row.guild_id='700000000000000007'}
                1005 {$row.author.bot=$true}
                1006 {$row.webhook_id='800000000000000008'}
            }
            $row
        }
        return
    }
    $text=@('Hello!','HELLO!','Hello!','rule-1000','edited','rule-1000')[$n-1]
    $row=@{id=[string]$n;channel_id=$ChannelId;timestamp=[DateTimeOffset]::UtcNow.ToString('o')
           author=@{id='300000000000000003';username='Fixture'};content=$text}
    $row
}
'@
$sdk=Join-Path $root 'Requirements/WebView2/SDK/1.0.4402.50'
Set-Content "$test/NuGet.Config" '<configuration><packageSources><clear /></packageSources></configuration>'
$envs=@{
    TMP="$test\tmp";TEMP="$test\tmp";DOTNET_CLI_HOME="$test\cli";NUGET_PACKAGES="$test\packages"
    NUGET_HTTP_CACHE_PATH="$test\http";PSModuleAnalysisCachePath="$test\ps-module-cache"
    DOTNET_CLI_TELEMETRY_OPTOUT=1;DOTNET_NOLOGO=1;DOTNET_GENERATE_ASPNET_CERTIFICATE='false'
    DOTNET_CLI_WORKLOAD_UPDATE_NOTIFY_DISABLE='true';DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
}
$previous=@{}
try{
    foreach($name in $envs.Keys){
        $previous[$name]=[Environment]::GetEnvironmentVariable($name)
        [Environment]::SetEnvironmentVariable($name,$envs[$name])
    }
    dotnet build "$hostPath/Ecc.Desktop.csproj" --configfile "$test/NuGet.Config" --disable-build-servers "-p:WebViewSdk=$sdk" -p:StartupObject=Ecc.Desktop.DiscordChannel -p:OutputType=Exe -clp:ErrorsOnly
    if($LASTEXITCODE){throw "Rules build failed in $test"}
    $app="$hostPath/bin/Debug/net10.0-windows/Ecc.Desktop.dll"
    dotnet $app $fixture
    if($LASTEXITCODE){throw "Rules persistence failed in $test"}
    dotnet $app $fixture --restart
    if($LASTEXITCODE){throw "Rules restart failed in $test"}
    powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $PSCommandPath -Worker
    if($LASTEXITCODE){throw 'Worker regression'}
}finally{
    foreach($name in $previous.Keys){[Environment]::SetEnvironmentVariable($name,$previous[$name])}
}
