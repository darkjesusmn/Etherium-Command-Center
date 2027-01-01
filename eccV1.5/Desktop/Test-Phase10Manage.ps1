# Offline Minecraft lifecycle fixtures. JAR names hold inert test bytes.
$ErrorActionPreference='Stop'
foreach($scriptName in 'WorkerTiming','LocalGuards','ModStaging','ModTransaction'){. "$PSScriptRoot\$scriptName.ps1"}
$fixture=LocalPath "$PSScriptRoot\m10-$([guid]::NewGuid().ToString('N'))"
$game="$fixture\Games\MC"
$mods="$game\mods"
$params=@{EccRoot=$fixture;GameRoot=$game;Prefix='MC';Kind='Minecraft';Revision='A'*64}
$ok={$true}
$script:events=[Collections.Generic.List[string]]::new()
$params.Trace={param($kind,$message) $script:events.Add("$kind $message")}
$script:blocked=0
function Assert-Blocked($Action,$Reason){
    try{$null=& $Action}
    catch{
        if($_.Exception.Message -notmatch $Reason){throw}
        $script:blocked++
        return
    }
    throw "Expected refusal matching $Reason."
}
function New-ManagedFixture([string]$Project,[string]$Name,[string[]]$Dependencies=@()){
    $inputPath="$fixture\input"
    [IO.File]::WriteAllText($inputPath,"fixture $Project")
    $stage=Invoke-EccModStage -Source $inputPath -RelativePath $Name -EccRoot $fixture -StageRoot "$fixture\Requirements\GameWork\ModStaging\$([guid]::NewGuid().ToString('N'))"
    $stage|Add-Member -NotePropertyMembers @{ProjectId=$Project;FileId='101';Name="Fixture $Project";Required=$Dependencies}
    $stage
}
function Get-ManagedFixture([string]$Project,[string]$State){
    foreach($event in @(Get-EccModHistory @params)){
        if($event.Status -ne 'Installed'){continue}
        foreach($pkg in $event.Packages){
            if($pkg.ProjectId -ne $Project){continue}
            if($pkg.State -cne $State -or $pkg.Path -notmatch '\.jar\z'){throw "Wrong managed state for $Project."}
            $enabled=Test-Path -LiteralPath "$mods\$($pkg.Path)" -PathType Leaf
            $disabled=Test-Path -LiteralPath "$mods\$($pkg.Path).disabled" -PathType Leaf
            if($enabled -ne ($State -eq 'Enabled') -or $disabled -ne ($State -eq 'Disabled')){throw 'On-disk mod state mismatch.'}
            if($State -ne 'Removed'){
                $leaf=if($enabled){$pkg.Path}else{"$($pkg.Path).disabled"}
                if((Get-EccModHash "$mods\$leaf") -ne $pkg.Sha256){throw 'Managed file hash changed.'}
            }
            return $pkg
        }
    }
    throw 'Missing managed package record.'
}
function Invoke-ManagedFixture($Package,$Action){
    Invoke-EccModTransaction @params -ManageAction $Action -ManagePackage $Package -CanApply $ok
}
try{
    $null=[IO.Directory]::CreateDirectory($mods)
    $lib=New-ManagedFixture 1 'library.jar'
    $plugin=New-ManagedFixture 2 'plugin.jar' @('1')
    $null=Invoke-EccModTransaction @params -Stage $lib,$plugin -CanApply $ok
    $a=Get-ManagedFixture 1 Enabled
    $b=Get-ManagedFixture 2 Enabled
    Assert-Blocked {Invoke-ManagedFixture $a Disable} 'dependents'
    Assert-Blocked {Invoke-ManagedFixture $a Uninstall} 'dependents'
    Assert-Blocked {Invoke-ManagedFixture $b Enable} 'already'
    Assert-Blocked {Invoke-ManagedFixture $b Delete} 'supported'
    Assert-Blocked {Invoke-EccModTransaction @params -Stage $plugin -ManageAction Disable -ManagePackage $b -CanApply $ok} 'supported'
    Assert-Blocked {Invoke-EccModTransaction @params -ManageAction Disable -ManagePackage $b -CanApply {$false}} 'Stop the server'
    $wrong=$params.Clone()
    $wrong.Kind='Hytale'
    Assert-Blocked {Invoke-EccModTransaction @wrong -ManageAction Disable -ManagePackage $b -CanApply $ok} 'supported'
    Assert-Blocked {Assert-EccModFile Minecraft 'manual.jar.disabled'} 'destination'
    $forged=$b.PSObject.Copy()
    $forged.Path='..\unrelated.jar'
    Assert-Blocked {Invoke-ManagedFixture $forged Uninstall} 'no longer current'
    $forged=$b.PSObject.Copy()
    $forged.Required=@()
    Assert-Blocked {Invoke-ManagedFixture $forged Disable} 'no longer current'
    [IO.File]::WriteAllText("$mods\plugin.jar",'external change')
    Assert-Blocked {Invoke-ManagedFixture $b Disable} 'missing or changed'
    [IO.File]::WriteAllText("$mods\plugin.jar",'fixture 2')
    [IO.File]::WriteAllText("$mods\plugin.jar.disabled",'manual')
    Assert-Blocked {Invoke-ManagedFixture $b Disable} 'occupied'
    Assert-Blocked {Invoke-ManagedFixture $b Uninstall} 'occupied'
    if([IO.File]::ReadAllText("$mods\plugin.jar.disabled") -cne 'manual'){throw 'Existing disabled copy lost.'}
    [IO.File]::Delete("$mods\plugin.jar.disabled")
    foreach($cancelAction in 'Disable','Uninstall'){
        $script:cancel=$false
        Assert-Blocked {
            Invoke-EccModTransaction @params -ManageAction $cancelAction -ManagePackage $b -CanApply $ok -Progress {$script:cancel=$true} -Cancelled {$script:cancel}
        } 'cancel'
        $null=Get-ManagedFixture 2 Enabled
    }
    $off=Invoke-ManagedFixture $b Disable
    $disabled=Get-ManagedFixture 2 Disabled
    Assert-Blocked {Invoke-ManagedFixture $b Uninstall} 'no longer current'
    $libOff=Invoke-ManagedFixture $a Disable
    Assert-Blocked {Invoke-ManagedFixture $disabled Enable} 'required'
    Assert-Blocked {Invoke-EccModTransaction @params -RestoreId $off.Id -CanApply $ok} 'required'
    Invoke-EccModTransaction @params -RestoreId $libOff.Id -CanApply $ok
    [IO.File]::WriteAllText("$mods\library.jar",'changed library')
    Assert-Blocked {Invoke-ManagedFixture $disabled Enable} 'required'
    [IO.File]::WriteAllText("$mods\library.jar",'fixture 1')
    $on=Invoke-ManagedFixture $disabled Enable
    $null=Get-ManagedFixture 2 Enabled
    Assert-Blocked {Invoke-EccModTransaction @params -RestoreId $off.Id -CanApply $ok} 'newer'
    Invoke-EccModTransaction @params -RestoreId $on.Id -CanApply $ok
    $disabled=Get-ManagedFixture 2 Disabled
    $removed=Invoke-ManagedFixture $disabled Uninstall
    $gone=Get-ManagedFixture 2 Removed
    Assert-Blocked {Invoke-ManagedFixture $gone Enable} 'no longer current'
    [IO.File]::WriteAllText("$mods\plugin.jar",'manual')
    Assert-Blocked {Invoke-EccModTransaction @params -RestoreId $removed.Id -CanApply $ok} 'No previous server files'
    if([IO.File]::ReadAllText("$mods\plugin.jar") -ne 'manual'){throw 'Manual file overwritten.'}
    [IO.File]::Delete("$mods\plugin.jar")
    Assert-Blocked {Invoke-EccModTransaction @params -RestoreId $removed.Id -CanApply $ok} 'No previous server files'
    $null=Invoke-EccModTransaction @params -Stage $plugin -CanApply $ok
    $b=Get-ManagedFixture 2 Enabled
    $removed=Invoke-ManagedFixture $b Uninstall
    $null=Get-ManagedFixture 2 Removed
    $backup="$fixture\Requirements\GameWork\Mods\MC\$($removed.Id)\files\plugin.jar"
    if([IO.File]::Exists($backup) -or !$removed.RestartRequired){throw 'Unexpected uninstall backup or missing restart requirement.'}
    Assert-Blocked {Invoke-EccModTransaction @params -RestoreId $removed.Id -CanApply $ok} 'No previous server files'
    $null=Get-ManagedFixture 2 Removed
    foreach($level in 'DEBUG','ERROR','PERF','CONTEXT'){
        if(!($script:events -match "^$level ")){throw 'Missing worker diagnostics.'}
    }
    if($script:events -match 'plugin.jar|library.jar|[A-Z]:\\'){throw 'Private data in trace.'}
    "PASS managed Minecraft enable, disable, both uninstall states, metadata-only history, rename restore and cancellation. $script:blocked negative checks."
}finally{
    if([IO.Path]::GetDirectoryName($fixture) -eq $PSScriptRoot -and [IO.Path]::GetFileName($fixture) -match '^m10-[a-f0-9]{32}$' -and
       [IO.Directory]::Exists($fixture)){[IO.Directory]::Delete((LocalPath $fixture),$true)}
}
