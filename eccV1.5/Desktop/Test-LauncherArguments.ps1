# Disposable launch plans only. No processes or real profiles are opened.
$ErrorActionPreference='Stop'
Push-Location (Split-Path $PSScriptRoot)
$folder=$null
try{
$dll=Join-Path $PWD 'Desktop/Host/bin/Portable/Ecc.ProfileTypes.dll'
if([IO.File]::Exists($dll)){[void][Reflection.Assembly]::LoadFrom($dll)}
Import-Module ./Modules/ProfileManager.psm1 -DisableNameChecking
if(!('Ecc.ConfigFiles' -as [type])){Add-Type -Path ./Modules/ConfigFiles.cs}
. ./Desktop/LocalGuards.ps1
. ./Desktop/ManagedLauncher.ps1
$folder=LocalPath (Join-Path (Join-Path $PWD Backups) ('ecc-bat-'+[guid]::NewGuid().ToString('N')))
$Root=$folder
$folder=Join-Path $Root 'Game'
$null=[IO.Directory]::CreateDirectory($folder)
$p=@{Executable='server.jar';LaunchArgs='nogui';KnownGame='Minecraft';FolderPath=$folder;EccDesktop=@{}}
function Assert-Bat($ok,$message){if(!$ok){throw $message}}
Assert-Bat ((Invoke-DesktopLauncher $p).argumentSource -eq 'direct') 'jar'
$p.Executable='start.bat';$file=Join-Path $folder start.bat
foreach($key in 'all','partial','none'){
$tail=@{all=' %*';partial=' %1 %2';none=''}[$key]
$text="@echo off`r`ncd /d `"%~dp0`"`r`nrem example`r`njava -Xmx4G -jar server.jar nogui$tail`r`npause"
[IO.File]::WriteAllText($file,$text)
$view=Invoke-DesktopLauncher $p
Assert-Bat ($view.argumentForwarding -eq $key) "$key $($view.message)"
}
$p.MaxRamGB=6
$view=Invoke-DesktopLauncher $p Apply
$copy=[IO.File]::ReadAllText((Get-DesktopManagedBatchPath $view.managedFile))
Assert-Bat (![IO.File]::Exists((Join-Path $folder $view.managedFile)) -and [IO.File]::Exists("$Root\Requirements\GameWork\Launchers\$($view.managedFile)")) 'portable copy'
Assert-Bat ($view.useVendorDirectory -and !$copy.Contains('%~dp0')) 'vendor working directory'
$portable=Get-DesktopManagedBatchPath $view.managedFile
$oldGameCopy=Join-Path $folder $view.managedFile
[IO.File]::Move($portable,$oldGameCopy)
Assert-Bat ((Invoke-DesktopLauncher $p).state -eq 'Changed') 'never fall back to a legacy game-local BAT'
[IO.File]::Move($oldGameCopy,$portable)
Assert-Bat ($copy -match '-Xmx6G -jar server.jar %\*' -and $copy -notmatch 'nogui|Xmx4G' -and [IO.File]::ReadAllText($file) -ceq $text -and $view.argumentSource -eq 'managed') 'copy'
$p.MaxRamGB=7
Assert-Bat ((Invoke-DesktopLauncher $p).state -eq 'Changed') 'stale'
$p.MaxRamGB=6
[IO.File]::WriteAllText($file,$text.Replace('rem example','rem changed'))
Assert-Bat ((Invoke-DesktopLauncher $p).state -eq 'Changed') 'changed vendor'
[IO.File]::WriteAllText($file,$text)
Assert-Bat ((Invoke-DesktopLauncher $p).state -eq 'Ready') 'vendor recovery'
[IO.File]::AppendAllText((Get-DesktopManagedBatchPath $view.managedFile),'rem changed')
Assert-Bat ((Invoke-DesktopLauncher $p).state -eq 'Changed') 'changed managed copy'
$restored=Invoke-DesktopLauncher $p Restore
Assert-Bat ($restored.argumentSource -eq 'batch' -and $restored.argumentForwarding -eq 'none' -and !$restored.canRestore) 'restore'
[IO.File]::WriteAllText($file,'call unsupported.bat %*')
Assert-Bat ((Invoke-DesktopLauncher $p).argumentForwarding -eq 'unknown') 'ambiguous'
$p=@{Executable='StartServer64.bat';KnownGame='ProjectZomboid';LaunchArgs='-servername "New World"';MinRamGB=4;MaxRamGB=8}
$pz='".\jre64\bin\java.exe" -Xms2G -Xmx6G zombie.network.GameServer -servername "Old World" %1 %2'
$r=New-DesktopBatchText $p $pz
Assert-Bat ($r -match '-Xms4G -Xmx8G zombie.network.GameServer %\*' -and $r -notmatch 'World') 'pz'
$p.LaunchArgs='-port 16261'
$r=New-DesktopBatchText $p $pz
Assert-Bat ($r -match 'GameServer -servername "Old World" %\*') 'PZ omitted server name'
'PASS direct, all/partial/none, copy, heap, stale, vendor recovery, copy change, ambiguous, PZ'
}finally{
    try{
        if($Root -and [IO.Directory]::Exists($Root) -and (Split-Path (LocalPath $Root)) -eq (Join-Path $PWD Backups) -and (Split-Path $Root -Leaf) -match '^ecc-bat-[a-f0-9]{32}$'){
            Remove-Item -LiteralPath $Root -Recurse -Force
        }
    }finally{Pop-Location}
}
