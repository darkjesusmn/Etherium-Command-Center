# PowerShell 7. Loopback only. Capture the handshake without trusting a test CA.
$ErrorActionPreference='Stop'
$ast=[Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot ../Modules/ServerManager.psm1),[ref]$null,[ref]$null)
. ([scriptblock]::Create($ast.Find({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Test-EccBackupEndpoint'},$true).Extent.Text))
. ([scriptblock]::Create($ast.Find({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Invoke-PalworldRestRequest'},$true).Extent.Text))
Import-Module (Join-Path $PSScriptRoot ../Modules/ApiOutcome.psm1) -DisableNameChecking
Import-Module (Join-Path $PSScriptRoot ../Modules/HttpResources.psm1) -DisableNameChecking
function _Log {}
function _TestProfileGame {$true}
$ast=[Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot ProfileBridge.ps1),[ref]$null,[ref]$null)
. ([scriptblock]::Create($ast.Find({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Assert-DesktopRestPolicy'},$true).Extent.Text))
. ([scriptblock]::Create($ast.Find({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'CommitProfile'},$true).Extent.Text))
function Fail($message){throw $message}
. (Join-Path $PSScriptRoot ServerMessages.ps1)
function Refuse($message){throw $message}
function Get-NetTCPConnection($LocalPort,$State,$ErrorAction){@{OwningProcess=$PID}}
$owner=[pscustomobject]@{}
$owner|Add-Member ScriptMethod Snapshot {@{Pid=-1}}
foreach($scheme in 'http','https'){
    $listener=[Net.Sockets.TcpListener]::new([ipaddress]::Loopback,0)
    $listener.Start()
    try{
        $profile=@{KnownGame='Palworld';RestProtocol=$scheme;RestPort=$listener.LocalEndpoint.Port;RestPollOnlyWhenRunning=$false}
        try{CommitProfile $profile;throw 'Offline save accepted'}catch{if($_ -notmatch 'Offline listeners'){throw}}
        $profile.RestPollOnlyWhenRunning=$true
        try{Assert-DesktopListener $owner $profile Rest 8212;throw 'Wrong owner accepted'}catch{if($_ -notmatch 'another process'){throw}}
        if($listener.Pending()){throw 'Blocked target contacted'}
        $job=Start-ThreadJob -ArgumentList $listener -ScriptBlock {
            param($server)
            $client=$server.AcceptTcpClient()
            try{
                $stream=$client.GetStream()
                $stream.ReadTimeout=4000
                $first=$stream.ReadByte()
                if($first -eq 71){
                    $reader=[IO.StreamReader]::new($stream)
                    while($reader.ReadLine()){}
                    $reply=[Text.Encoding]::ASCII.GetBytes("HTTP/1.1 200 OK`r`nContent-Type: application/json`r`nContent-Length: 2`r`nConnection: close`r`n`r`n{}")
                    $stream.Write($reply,0,$reply.Length)
                }
                $first
            }finally{$client.Dispose()}
        }
        $result=& {param($p) Invoke-PalworldRestRequest -Profile $p -RestHost 127.0.0.1 -Port $p.RestPort -Password fixture -Endpoint /v1/api/players -ReturnMeta -DesktopLocal} $profile
        if(!(Wait-Job $job -Timeout 6)){throw 'No request'}
        $byte=Receive-Job $job
        if($scheme -eq 'https' -and ($byte -ne 22 -or $result.Success)){throw 'Expected TLS handshake and failed trust'}
        if($scheme -eq 'http' -and ($byte -ne 71 -or !$result.Success)){throw 'Expected HTTP GET success'}
        if($listener.Pending()){throw 'Unexpected fallback'}
        "PASS $scheme offline blocked, wrong owner blocked, first byte $byte, success $($result.Success)"
    }finally{$listener.Stop();if($job){Remove-Job $job -Force}}
}


