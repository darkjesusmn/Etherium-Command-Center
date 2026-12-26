# Disposable INI only. No server, network or Steam access.
$ErrorActionPreference='Stop'
if(!('Ecc.ConfigFiles' -as [type])){Add-Type -Path "$PSScriptRoot\..\Modules\ConfigFiles.cs"}
. "$PSScriptRoot\PzChanges.ps1"
. "$PSScriptRoot\PzMarket.ps1"
function Refuse($reason){throw $reason}
function Local($path){if($path -cne $script:fixture){throw 'Path outside fixture'};return $path}
function Assert-PzRefusal($request,$pattern){
    $hash=(Get-FileHash -LiteralPath $fixture).Hash
    try{Set-PzMod $inventory $request;throw 'Unexpected save'}catch{if($_.Exception.Message -notmatch $pattern){throw}}
    if((Get-FileHash -LiteralPath $fixture).Hash -ne $hash){throw 'Refusal changed the INI'}
}
$dir=Join-Path ([IO.Path]::GetTempPath()) ('ecc-pz-'+[guid]::NewGuid().ToString('N'))
$null=[IO.Directory]::CreateDirectory($dir)
$fixture=Join-Path $dir 'fixture.ini'
try{
    $initial=";keep this comment`r`nMods=\Existing`r`nWorkshopItems=999`r`nOther=keep`r`n"
    if((Edit-PzKeys $initial "`r`n" Uninstall 'Disabled' '999' @{} $true) -cne $initial.Replace('999','')){throw 'Disabled mod unsubscription mismatch'}
    if((Edit-PzKeys $initial "`r`n" Enable 'Count' '999' @{} $false) -cne $initial.Replace('Existing','Existing;\Count')){throw 'Single mod enable mismatch'}
    [IO.File]::WriteAllText($fixture,$initial)
    $mods=@(foreach($n in 1..500){@{id="Mod$n";enabled=$false;installed=$true;workshopId=[string][Math]::Ceiling($n/2);versions=@('42');requires=@()}})
    $mods[1].requires=@('Mod1')
    $inventory=@{configPath=$fixture;configHash=[Ecc.ConfigFiles]::Read($fixture,$null).Hash;complete=$true;mods=$mods}
    $selection=@($mods | ForEach-Object {@{id=$_.id;workshopId=$_.workshopId}})
    $request=@{op='Enable';configHash=$inventory.configHash;selection=@($selection[1])}
    Assert-PzRefusal $request 'requires'
    $request.selection=@($selection[0],$selection[0])
    Assert-PzRefusal $request 'ambiguous'
    $request.selection=$selection
    $inventory.complete=$false
    Assert-PzRefusal $request 'complete inventory'
    $inventory.complete=$true
    $result=Set-PzMod $inventory $request
    $saved=[IO.File]::ReadAllText($fixture)
    if([IO.File]::ReadAllText((Join-Path $dir $result.backupName)) -cne $initial -or
        ([regex]::Matches($saved,'\\Mod\d+')).Count -ne 500 -or ($saved -split "`r`n")[2].Split(';').Count -ne 251){throw 'Batch enable or backup mismatch'}
    Assert-PzRefusal $request 'INI changed'
    foreach($m in $mods){$m.enabled=$true}
    $inventory.configHash=$result.configHash
    $request.configHash=$inventory.configHash
    $request.op='Disable'
    $request.selection=@($selection[0])
    Assert-PzRefusal $request 'requires'
    $request.selection=$selection
    $result=Set-PzMod $inventory $request
    if([IO.File]::ReadAllText((Join-Path $dir $result.backupName)) -cne $saved -or
        [IO.File]::ReadAllText($fixture) -cne ($saved -replace ';\\Mod\d+','')){throw 'Batch disable or backup mismatch'}
    $url='https://images.steamusercontent.com/ugc/123/0123456789abcdef0123456789abcdef01234567/'
    if((Get-PzArtwork @{preview_url=$url+'?secret=1'}) -cne $url -or (Get-PzArtwork @{preview_url=$url.Replace('.com/','.com.example/')})){throw 'Thumbnail validation failed'}
    'PASS 500 mods, shared subscriptions, backup contents, stale/duplicate/incomplete/dependency refusals, thumbnail validation'
}finally{
    if([IO.Path]::GetDirectoryName($fixture) -ceq $dir -and $dir -match '\\ecc-pz-[a-f0-9]{32}$'){
        Get-ChildItem -LiteralPath $dir -File -Filter 'fixture.ini*' | Remove-Item
        [IO.Directory]::Delete($dir)
    }
}
