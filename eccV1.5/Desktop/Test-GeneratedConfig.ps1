$ErrorActionPreference='Stop'
# Exercise the same Windows PowerShell worker runtime as ProfileChannel,
# including its .NET Framework JSON codec, when started from PowerShell 7.
if($PSVersionTable.PSEdition -ne 'Desktop'){
    $worker=Join-Path ([Environment]::SystemDirectory) 'WindowsPowerShell\v1.0\powershell.exe'
    & $worker -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $PSCommandPath
    if($LASTEXITCODE){throw 'Generated editor worker tests failed.'}
    return
}
Import-Module "$PSScriptRoot\..\Modules\ConfigDocuments.psm1" -DisableNameChecking
$ast=[Management.Automation.Language.Parser]::ParseFile("$PSScriptRoot\ConfigBridge.ps1",[ref]$null,[ref]$null)
foreach($fn in $ast.FindAll({param($n)$n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -in 'GeneratedConfig','Reject'},$true)){
    . ([scriptblock]::Create($fn.Extent.Text))
}
function Test-GeneratedEdit($file,$text,$key,[string]$old,[string]$new){
    $request=@{changes=@()}
    $entry=@{name=$file}
    $fields=(GeneratedConfig $entry $text).fields
    $field=@($fields|Where-Object {$_.key -ceq $key})
    if($field.Count -ne 1 -or $field[0].value -cne $old){throw "$file field mismatch for $key"}
    $request.changes=@(@{id=$field[0].id;value=$new})
    $result=GeneratedConfig $entry $text
    if($result.text -cne $text.Replace($old,$new)){throw "$file unrelated changes"}
}
Test-GeneratedEdit 'server.properties' "# sample`r`npvp=true`nmotd=some # text`r`n" pvp true false
Test-GeneratedEdit 'servertest.ini' "[Server]`r`nPVP = true ; pvp`nMods=Mod1;Mod2" PVP true false
Test-GeneratedEdit 'SandboxVars.lua' "SandboxVars = {`r`n    Zombies = 4, -- spawn`n}`n" Zombies 4 3
Test-GeneratedEdit 'Game.ini' "[/Script/Engine.GameSession]`nMaxPlayers=5  # cap`n" MaxPlayers 5 6
Test-GeneratedEdit 'sample.cfg' 'title = "A # area"  ; note' title '"A # area"' '"B"'
Test-GeneratedEdit 'sample.conf' 'Mode: Active   ' Mode Active Other
'Generated config round trips PASS for properties, INI, Lua, CFG, CONF and mixed line endings'
