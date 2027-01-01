$ErrorActionPreference='Stop'
. "$PSScriptRoot\CommandBridge.ps1"
. "$PSScriptRoot\PlayerPolicy.ps1"
$ast=[Management.Automation.Language.Parser]::ParseFile("$PSScriptRoot\..\Modules\ServerManager.psm1",[ref]$null,[ref]$null)
$parser=$ast.Find({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq '_ParseHytaleWhoText'},$true)
. ([scriptblock]::Create($parser.Extent.Text))
function Confirm-Roster($ok,$label){if(!$ok){throw $label}}
$marker='[2026/12/25 03:43:47   INFO]          [CommandManager] Console executed command: who'
$zero='default (0): : (empty)'
$one=_ParseHytaleWhoText "$marker`ndefault (1): : DarkJesusMN (DarkJesusMN)"
Confirm-Roster ($one.Available -and $one.Count -eq 1 -and $one.Names[0] -ceq 'DarkJesusMN') 'Populated live Hytale response'
foreach($bad in @(
    "$marker`ndefault (1): : Alice (Bob)",
    $zero,"<chat> $marker`n$zero","$marker extra`n$zero","$marker`nBob: $zero",
    "$marker`ndefault (2): : Alice","$marker`ndefault (0): : (empty) trailing",
    "$marker`ndefault (2): Alice, Alice","$marker`ndefault (0): Alice",
    "$marker`n$zero`nother (1): ","$marker`n$zero`n$marker",
    "$marker`ndefault (999999999999999999): ","$marker`n[CommandManager] Console executed command: help`n$zero"
)){
    Confirm-Roster (!(_ParseHytaleWhoText $bad).Available) "Accepted invalid reply $bad"
}
$full=_ParseHytaleWhoText "$marker`r`n$zero`r`nsecond (2): : Alice, Bob"
Confirm-Roster ($full.Available -and $full.Count -eq 2 -and ($full.Names -join ',') -eq 'Alice,Bob') 'Multiple worlds'
function Refuse($reason){throw $reason}
function Send-DesktopServerMessage($key,$payload){
    Confirm-Roster ($payload.text -eq 'who') 'Unexpected command'
    @{route='STDIN'}
}
$manager=New-Module -ScriptBlock {
    param($definition)
    . ([scriptblock]::Create($definition))
    function _GetProfileKnownGame($p){'Hytale'}
} -ArgumentList $parser.Extent.Text
$entry=@{Pid=1234;StartTime=[datetime]::UtcNow.AddHours(-1);DesktopIdle=@{game='Hytale';first=5;empty=2;next=[datetime]::MinValue}}
$state=@{RunningServers=@{HY=$entry};Profiles=@{HY=@{KnownGame='Hytale';EccDesktop=@{protocol='STDIN'}}}}
$source=@{ReadyEligible=$true;Reader=@{Position=0;BufferedChars=0}}
$file=[IO.Path]::GetTempFileName()
$tails=@(@{Key='HY';Launch=$entry;Readers=@{$file=$source}})
function Test-WhoReply($line){
    $entry.DesktopIdle.next=[datetime]::MinValue
    $null=Invoke-DesktopPlayerPolicy HY
    Confirm-Roster ($null -ne $script:desktopRosters.HY) 'No pending roster'
    Observe-DesktopPlayers HY $marker $source
    Observe-DesktopPlayers HY $line $source
    $script:desktopRosters.HY.until=[datetime]::UtcNow.AddSeconds(6)
    $script:desktopRosters.HY.settle=[datetime]::UtcNow.AddMilliseconds(-1)
    $entry.DesktopIdle.next=[datetime]::MinValue
    Invoke-DesktopPlayerPolicy HY
}
try{
    $state.DesktopTrackLaunch=$true
    function Test-EccHytaleJoinable {return $false}
    $entry.DesktopRoster=@{Count=0;Observed=[datetime]::UtcNow.AddMinutes(-10);Until=[datetime]::UtcNow.AddSeconds(10)}
    $login=Invoke-DesktopPlayerPolicy HY
    Confirm-Roster ($login.state -eq 'Authenticating' -and !$login.stop -and !$entry.DesktopRoster) 'No idle stop during authorization'
    $state.DesktopTrackLaunch=$false
    $first=Test-WhoReply $zero
    Confirm-Roster ($first.state -eq 'Countdown' -and $entry.DesktopIdle.due -eq $entry.DesktopRoster.Observed.AddMinutes(5)) 'Confirmed startup empty starts timer'
    $occupied=Test-WhoReply 'default (1): : Alice'
    Confirm-Roster ($occupied.state -eq 'Occupied' -and $entry.DesktopRoster.Names[0] -eq 'Alice') 'Player cancels countdown'
    Observe-DesktopPlayers HY "[Universe|P] Removing player 'Alice'" $source
    Confirm-Roster (!$entry.DesktopRoster) 'Leave invalidates previous roster'
    $empty=Test-WhoReply $zero
    Confirm-Roster ($empty.state -eq 'Countdown' -and $entry.DesktopIdle.due -eq $entry.DesktopRoster.Observed.AddMinutes(2)) 'After-leave timer'
    $entry.DesktopIdle.emptySince=[datetime]::UtcNow.AddMinutes(-3)
    $entry.DesktopReadyConfirmed=$false
    $unready=Test-WhoReply $zero
    Confirm-Roster (!$unready.stop -and $unready.state -eq 'Confirming') 'Empty cannot trigger shutdown before readiness'
    $entry.DesktopReadyConfirmed=$true
    Confirm-Roster ((Test-WhoReply $zero).stop) 'Distinct empty after deadline'
    $entry.DesktopIdle.cooldown=$null
    $entry.DesktopRoster=$null
    $null=Test-WhoReply 'default (2): Alice'
    $script:desktopRosters.HY.until=[datetime]::UtcNow.AddSeconds(-1)
    $entry.DesktopIdle.next=[datetime]::MinValue
    $unknown=Invoke-DesktopPlayerPolicy HY
    Confirm-Roster (!$unknown.stop -and !$entry.DesktopRoster -and $unknown.reason -match 'who') 'Unknown must explain failed who'
    [IO.File]::AppendAllText($file,"$marker`n$zero")
    $entry.DesktopIdle.next=[datetime]::MinValue
    $backlog=Invoke-DesktopPlayerPolicy HY
    Confirm-Roster (!$backlog.changed -and !$backlog.stop -and $backlog.reason -match 'caught up' -and !$script:desktopRosters.HY) 'Stale backlog and warning suppression'
    $entry.DesktopIdle.next=[datetime]::MinValue
    $entry.DesktopIdle.warnUntil=[datetime]::MinValue
    Confirm-Roster ((Invoke-DesktopPlayerPolicy HY).changed) 'Repeat after warning interval'
    'Hytale roster and idle fixtures PASS'
}finally{Remove-Item -LiteralPath $file}
