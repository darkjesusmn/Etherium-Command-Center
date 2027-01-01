param([switch]$Native)
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
$test=Join-Path $PSScriptRoot ("Host\obj\phaseH\embed\discord-media-"+[guid]::NewGuid().ToString("N"))
$hostPath=Join-Path $test 'Desktop\Host'
$fixture=Join-Path $test 'Fixture'
New-Item -ItemType Directory -Path $hostPath,"$fixture\Desktop","$fixture\Modules","$fixture\Config\Branding","$test\Modules","$test\Tools" | Out-Null
Copy-Item "$root\Tools\EccUpdate*.ps1" "$test\Tools"
Copy-Item "$PSScriptRoot\Host\*.cs","$PSScriptRoot\Host\Ecc.Desktop.csproj","$PSScriptRoot\Host\Ecc.UpdateFiles.txt","$PSScriptRoot\Test-DiscordUploads.cs" $hostPath
Copy-Item "$PSScriptRoot\Ecc.Version.props" (Split-Path $hostPath)
Copy-Item "$root\Modules\PerformanceCounterReader.cs","$root\Modules\BoundedLogReader.cs" "$test\Modules"
Copy-Item "$PSScriptRoot\DiscordBridge.ps1","$PSScriptRoot\DiscordRules.ps1","$PSScriptRoot\WorkerTiming.ps1" "$fixture\Desktop"
Copy-Item "$root\Modules\HttpResources.psm1" "$fixture\Modules"
Copy-Item "$root\Config\Branding\patchy.png" "$fixture\Config\Branding"
# Exercise production multipart serialization in the disposable Windows PowerShell
# worker. Replace the HTTP factory and receipt only. Never open a socket.
$source=Get-Content -Raw -LiteralPath "$root\Modules\DiscordListener.psm1"
$start=$source.IndexOf('$req = [System.Net.HttpWebRequest]::Create($url)')
$end=$source.IndexOf('$resp   = $req.GetResponse()')
if($start -lt 0 -or $end -le $start){throw 'Discord mock boundaries missing'}
$fake=@'
        if($Token -cne 'SYNTHETIC-UPLOAD-FIXTURE'){throw 'Unexpected identity'}
        $PollOutcome.outcome='returned'
        $PollOutcome.statusCode=200
        $bot=@{username='Fixture';bot=$true;id='100000000000000001'}
        if($Path -eq '/users/@me'){return ($bot|ConvertTo-Json -Compress)}
        if($Method -eq 'GET'){return '[]'}
        if($Path -ne '/channels/200000000000000002/messages' -or $Method -ne 'POST'){throw 'Unexpected destination'}
        $script:sequence++
        $req=[pscustomobject]@{Method='';AllowAutoRedirect=$true;ContentType='';UserAgent='';Headers=@{};Timeout=0;ReadWriteTimeout=0;ContentLength=0;Stream=[IO.MemoryStream]::new()}
        $req|Add-Member ScriptMethod GetRequestStream { return $this.Stream }
'@
$verify=@'
        $posted=ConvertFrom-Json -InputObject $Body
        if($null -eq $posted.allowed_mentions.parse -or $posted.allowed_mentions.parse.Count -or
           $posted.embeds.Count -ne 1 -or $Body.Contains('upload') -or $Body.Contains('base64')){throw 'Invalid JSON'}
        $rich=$posted.embeds[0]
        if($rich.color -ne 1193046 -or $rich.footer.text -cne 'end' -or !$rich.fields[0].inline){throw 'Formatting changed'}
        $wire=[Text.Encoding]::GetEncoding(28591).GetString($req.Stream.ToArray())
        if($wire.Length -ne $req.ContentLength -or $req.AllowAutoRedirect){throw 'Request length or redirect mismatch'}
        if($posted.attachments.Count){
            if($req.ContentType -notmatch '^multipart/form-data; boundary=(ECC[a-f0-9]+)$'){throw 'Missing boundary'}
            $sep='--'+$Matches[1]
            $parts=$wire -csplit [regex]::Escape($sep)
            if($parts.Count -ne 3+$posted.attachments.Count -or $parts[-1] -cne "--`r`n"){throw 'Wrong part count'}
            $json=$parts[1] -split "`r`n`r`n",2
            if(!$json[0].Contains('name="payload_json"') -or $json[1] -cne ([Text.Encoding]::GetEncoding(28591).GetString([Text.Encoding]::UTF8.GetBytes($Body))+"`r`n")){throw 'Bad JSON part'}
            for($j=0;$j -lt $posted.attachments.Count;$j++){
                $item=$posted.attachments[$j]
                $f=$item.filename
                $mime=if($f.EndsWith('.jpg')){'image/jpeg'}else{'image/png'}
                $part=$parts[$j+2] -split "`r`n`r`n",2
                if($item.id -ne $j -or !$part[0].Contains(('name="files[{0}]"; filename="{1}"' -f $j,$f)) -or !$part[0].Contains("Content-Type: $mime")){throw 'Bad file metadata'}
                if($part[1] -cne ([Text.Encoding]::GetEncoding(28591).GetString($files[$j].bytes)+"`r`n")){throw 'Bad binary part'}
            }
        }elseif($wire -cne [Text.Encoding]::GetEncoding(28591).GetString([Text.Encoding]::UTF8.GetBytes($Body))){throw 'Expected plain JSON'}
        if($posted.content -cnotmatch '^\[BOT\](?: (?!\[BOT\])|$)'){throw 'Wrong manual sender marker'}
        if($posted.content -ceq '[BOT] deny'){
            $PollOutcome.outcome='http_failure'
            $PollOutcome.statusCode=403
            return
        }
        # Carry layout through the fake author name for host-side assertions.
        $bot.username=($posted.attachments.filename -join ',')+'|'+$rich.thumbnail.url+'|'+$rich.image.url
        $sent=@{author=$bot;id=[string]$script:sequence;channel_id='200000000000000002';timestamp=[datetime]::UtcNow.ToString('o');content=$posted.content;embeds=$posted.embeds;attachments=$posted.attachments}
        if($posted.content -ceq '[BOT] stripped'){$sent.embeds=@()}
        return (ConvertTo-Json -InputObject $sent -Depth 8 -Compress)
'@
$source=$source.Insert($end,$verify+"`n").Replace('$req = [System.Net.HttpWebRequest]::Create($url)',$fake)
Set-Content -LiteralPath "$fixture\Modules\DiscordListener.psm1" -Value $source -Encoding utf8BOM
$sdk=Join-Path $root 'Requirements\WebView2\SDK\1.0.4402.50'
$previousAddGlobalTools=$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH
try {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    if($Native){
        Copy-Item "$PSScriptRoot/Test-DiscordNative.cs" $hostPath
        Copy-Item "$PSScriptRoot/Web/embed-editor.*" $fixture
        $manifest=Get-Content -LiteralPath "$root/Requirements/Windows-x64.json" -Raw | ConvertFrom-Json
        $runtime=@($manifest.Groups.Folder | Where-Object { $_ -match '^WebView2/Runtime/[0-9.]+$' })
        if($runtime.Count -ne 1){throw 'Expected one portable WebView2 runtime'}
        dotnet build "$hostPath/Ecc.Desktop.csproj" "-p:WebViewSdk=$sdk" -p:StartupObject=Ecc.Desktop.NativeDiscordProbe -p:OutputType=Exe --verbosity quiet
        if($LASTEXITCODE){throw 'Native Discord test build failed'}
        dotnet "$hostPath/bin/Debug/net10.0-windows/Ecc.Desktop.dll" $fixture (Join-Path "$root/Requirements" $runtime[0])
        if($LASTEXITCODE){throw 'Native Discord test failed'}
        return
    }
    dotnet build "$hostPath\Ecc.Desktop.csproj" "-p:WebViewSdk=$sdk" -p:StartupObject=Ecc.Desktop.DiscordChannel -p:OutputType=Exe --verbosity quiet
    if($LASTEXITCODE){throw 'Discord test build failed'}
    dotnet "$hostPath\bin\Debug\net10.0-windows\Ecc.Desktop.dll" $fixture
    if($LASTEXITCODE){throw "Discord media test failed. Fixture retained at $test"}
} finally {
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH=$previousAddGlobalTools
}
