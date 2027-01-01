# Native, offline publisher JAR exercise. All game, host and browser state is disposable.
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
$test=Join-Path $PSScriptRoot ('Host\obj\jar-'+[guid]::NewGuid().ToString('N').Substring(0,12))
$desktop=Join-Path $test Desktop
$hostPath=Join-Path $desktop Host
$web=Join-Path $desktop Web
New-Item -ItemType Directory -Path "$hostPath\bin\Portable",$web,"$test\Modules","$test\tmp" | Out-Null
Write-Host "Disposable native test: $test"
Copy-Item "$PSScriptRoot\Host\*.cs","$PSScriptRoot\Host\Ecc.Desktop.csproj","$PSScriptRoot\Host\Ecc.UpdateFiles.txt","$PSScriptRoot\Test-Phase10NativeJar.cs" $hostPath
foreach($name in 'HytaleManagement.psm1','HytaleTransfers.cs','Operations.psm1','UiTheme.psm1','DiagnosticPolicy.psm1'){
    Copy-Item "$root\Modules\$name" "$test\Modules"
}
Copy-Item "$root\Modules\PerformanceCounterReader.cs","$root\Modules\BoundedLogReader.cs","$root\Modules\ProfileManager.psm1","$root\Modules\Diagnostics.psm1","$root\Modules\CatalogCache.psm1" "$test\Modules"
foreach($file in 'Ecc.Version.props','WorkerTiming.ps1','LocalGuards.ps1','ModStaging.ps1','ModTransaction.ps1','ModHistory.ps1','ModProvider.ps1','MinecraftInventory.ps1'){
    Copy-Item "$PSScriptRoot\$file" $desktop
}
foreach($file in 'lan-users.*','icons.js','art.js','tools.js','mod-view.js','tools.css','desktop.css','mod-view.css','landscape.svg'){
    Copy-Item "$PSScriptRoot\Web\$file" $web
}
$utf8=[Text.UTF8Encoding]::new($false)
Add-Type -AssemblyName System.IO.Compression

# Substitute provider metadata at the fixture hook only. The host, worker, validation,
# staging, installation and restore paths run locally with no key or download.
$worker=[IO.File]::ReadAllText("$PSScriptRoot\GameToolsBridge.ps1")
$hook='$policy.Api=CurseForgeOptions'
if(!$worker.Contains($hook)){throw 'Missing API fixture seam'}
$worker=$worker.Replace($hook,'$policy.Api=@{GameId=70216;ClassId=9137}; . "$Root\NativeFixture.ps1"')
[IO.File]::WriteAllText("$desktop\GameToolsBridge.ps1",$worker,[Text.UTF8Encoding]::new($true))
$provider=@'
$script:fixtureRelease=@{id=11;modId=1;gameId=432;fileName='example.jar';fileLength=__SIZE__;fileDate='2025-01-01';releaseType=1;displayName='Offline release';isAvailable=$true;hashes=@(@{algo=1;value='__SHA1__'});gameVersions=@('1.21.1','Fabric','Server');dependencies=@()}
$script:fixtureProject=@{id=1;gameId=432;classId=6;name='Offline';allowModDistribution=$false;latestFiles=@($script:fixtureRelease)}
if($game -eq 'Hytale'){
    $script:fixtureProject.gameId=$script:fixtureRelease.gameId=70216
    $script:fixtureProject.classId=9137
    $script:fixtureRelease.gameVersions=@('1.21.1','Server')
}
$policy.DownloadFixture={throw 'No provider downloads allowed'}
$policy.ApiFixture={param($route)
    switch -Regex ($route){
        '^mods/search[?]' {return @{data=@($script:fixtureProject);pagination=@{totalCount=1}}}
        '^mods/1$' {return @{data=$script:fixtureProject}}
        '^mods/1/files/11$' {return @{data=$script:fixtureRelease}}
        '^mods/1/files[?]' {return @{data=@($script:fixtureRelease)}}
        default {throw "Unknown fixture route: $route"}
    }
}
'@

# Keep the wizard's actual browser/native request code, without initializing unrelated tools.
$wizard=[IO.File]::ReadAllText("$PSScriptRoot\Web\wizard.js")
function Get-WizardCode($from,$to){
    $start=$wizard.IndexOf($from)
    $stop=$wizard.IndexOf($to,$start)
    if($start -lt 0 -or $stop -le $start){throw 'Wizard request bridge not found'}
    $wizard.Substring($start,$stop-$start)
}
$bridge=(Get-WizardCode ' let nextRequest=0' ' if(nativeProfiles){')+(Get-WizardCode '   window.toolRequest=' '   window.openDeviceLink=')
[IO.File]::WriteAllText("$web\bridge.js",$bridge,$utf8)
$html=@'
<!doctype html><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'self' file:; script-src file: 'unsafe-inline'; style-src file: 'unsafe-inline'; connect-src 'none'; img-src file: data:">
<link rel="stylesheet" href="desktop.css"><link rel="stylesheet" href="tools.css"><link rel="stylesheet" href="mod-view.css">
<section id="panel" class="content" style="position:fixed;inset:10px;overflow:auto"></section>
<script>
window.failure=''
window.onerror=(e,url,line)=>failure=String(e)+' '+url+' '+line
window.onunhandledrejection=e=>failure=String(e.reason)
const nativeProfiles=true,serverLocked=()=>false
const p={id:'__ID__',prefix:'TEST',profile:'Isolated',setup:{revision:'__REV__'},checked:true,online:false,tools:{}}
const btn=text=>[...panel.querySelectorAll('button')].find(b=>b.textContent.trim()===text&&!b.disabled)
const setField=(label,value)=>{const element=panel.querySelector('[aria-label="'+label+'"]');element.value=value;element.dispatchEvent(new Event(element.tagName==='SELECT'?'change':'input',{bubbles:true}))}
</script>
<script src="icons.js"></script><script src="art.js"></script><script src="bridge.js"></script>
<script src="mod-view.js"></script><script src="tools.js"></script>
<script>renderGameTool(panel,'__GAME__ Mods',p,()=>{})</script>
'@

# The test runs both managers in separate data directories with one rebuilt host.
foreach($game in 'Minecraft','Hytale'){
    $data="$test\$game"
    New-Item -ItemType Directory -Path "$data\Profiles","$data\Games\TEST\mods","$data\Picked" | Out-Null
    $profile="$data\Profiles\TEST.json"
    [IO.File]::WriteAllText($profile,(@{Prefix='TEST';KnownGame=$game;GameName=$game;FolderPath="$data\Games\TEST";ProcessName='java';ExePath='java.exe'}|ConvertTo-Json),$utf8)
    $revision=(Get-FileHash $profile).Hash
    $jar="$data\Picked\publisher $([char]0xE9).jar"
    $zip=[IO.Compression.ZipArchive]::new([IO.File]::Create($jar),[IO.Compression.ZipArchiveMode]::Create)
    try{
        if($game -eq 'Minecraft'){
            $manifest='fabric.mod.json';$content='{"schemaVersion":1,"id":"synthetic","version":"1","environment":"*"}'
        }else{
            $manifest='manifest.json';$content='{"Group":"Example","Name":"Synthetic","Version":"1.0.0"}'
        }
        $out=[IO.StreamWriter]::new($zip.CreateEntry($manifest).Open(),$utf8)
        try{$out.Write($content)}finally{$out.Dispose()}
    }finally{$zip.Dispose()}
    [IO.File]::WriteAllText("$data\NativeFixture.ps1",$provider.Replace('__SIZE__',([IO.FileInfo]$jar).Length.ToString()).Replace('__SHA1__',(Get-FileHash $jar -Algorithm SHA1).Hash),$utf8)
    $id=if($game -eq 'Hytale'){'hy'}else{'mc'}
    [IO.File]::WriteAllText("$web\$game.html",$html.Replace('__ID__',$id).Replace('__GAME__',$game).Replace('__REV__',$revision),$utf8)
}
$sdk=Join-Path $root 'Requirements\WebView2\SDK\1.0.4402.50'
$runtime=(Get-ChildItem "$root\Requirements\WebView2\Runtime\*\msedgewebview2.exe" -File | Sort-Object FullName -Descending | Select-Object -First 1).DirectoryName
$dotnet=(Get-ChildItem "$root\Requirements\DotNet\*\dotnet.exe" -File | Sort-Object FullName -Descending | Select-Object -First 1).FullName
if(!$runtime -or !$dotnet){throw 'Missing portable desktop runtime'}
$settings=@{DOTNET_CLI_HOME="$test\cli";TEMP="$test\tmp";TMP="$test\tmp";DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false';DOTNET_CLI_TELEMETRY_OPTOUT=1;DOTNET_SKIP_FIRST_TIME_EXPERIENCE=1;DOTNET_NOLOGO=1;DOTNET_CLI_WORKLOAD_UPDATE_NOTIFY_DISABLE='true';NUGET_PACKAGES="$test\packages";WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS=$null;WEBVIEW2_BROWSER_EXECUTABLE_FOLDER=$runtime;WEBVIEW2_USER_DATA_FOLDER="$test\WebView"}
$old=@{}
try{
    foreach($key in $settings.Keys){$old[$key]=[Environment]::GetEnvironmentVariable($key);[Environment]::SetEnvironmentVariable($key,$settings[$key])}
    dotnet build "$hostPath\Ecc.Desktop.csproj" "-p:WebViewSdk=$sdk" -p:StartupObject=Ecc.Desktop.NativeModTest -p:OutputType=Exe -p:NuGetAudit=false -p:UseSharedCompilation=false "-p:RestoreSources=$hostPath" --verbosity quiet -clp:ErrorsOnly
    if($LASTEXITCODE){throw 'Native test build failed'}
    # Match Tools/Test-EccSourceCheckout.ps1. No prebuilt worker assembly is required.
    $automation=Get-ChildItem -LiteralPath "$env:windir\Microsoft.NET\assembly\GAC_MSIL\System.Management.Automation" -Filter System.Management.Automation.dll -File -Recurse | Select-Object -First 1
    if(!$automation){throw 'Missing Windows PowerShell assembly.'}
    $sources='Diagnostics','ConfigFiles','LaunchTokens','UiTheme','Operations','PriorityLaunchJob','ManagedOutputCapture','BoundedLogReader' | ForEach-Object {Join-Path $root "Modules\$_.cs"}
    & "$env:SystemRoot\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:library /optimize+ "/out:$hostPath\bin\Portable\Ecc.ProfileTypes.dll" "/reference:$($automation.FullName)" /reference:System.Windows.Forms.dll,System.Web.Extensions.dll,System.Core.dll,System.Drawing.dll $sources
    if($LASTEXITCODE){throw 'Could not build the worker assembly'}
    $hashes=foreach($file in 'ModProvider.ps1','ModStaging.ps1','Host\GameToolChannel.cs','Web\tools.js'){
        $hash=(Get-FileHash "$desktop\$file").Hash
        if($hash -ne (Get-FileHash "$PSScriptRoot\$file").Hash){throw "Source changed during build: $file"}
        "$file $hash"
    }
    [IO.File]::WriteAllLines("$test\Sources.txt",[string[]]$hashes,$utf8)
    foreach($game in 'Minecraft','Hytale'){
        [Environment]::SetEnvironmentVariable('WEBVIEW2_USER_DATA_FOLDER',"$test\$game\WebView")
        & $dotnet "$hostPath\bin\Debug\net10.0-windows\Ecc.Desktop.dll" $test $runtime $game
        if($LASTEXITCODE){throw "Native $game test failed"}
    }
}finally{
    foreach($key in $old.Keys){[Environment]::SetEnvironmentVariable($key,$old[$key])}
}
