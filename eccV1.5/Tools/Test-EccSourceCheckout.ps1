#requires -Version 7.0
[CmdletBinding()]
param([string]$SdkArchive,[string]$HostOutputDirectory)
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
$clock=[Diagnostics.Stopwatch]::StartNew()
try {
    if ($root.StartsWith('\\')) {throw 'Use a fresh local source checkout.'}
    $scratch=Join-Path $root ('Desktop/Host/obj/source-check-'+[guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($scratch)
    Write-Verbose '[DEBUG] Reading pinned WebView2 development dependency.'
    $group=(Get-Content "$root/Requirements/Windows-x64.json" -Raw | ConvertFrom-Json).Groups[1]
    $pkg=$group.Packages[0]
    if (!$SdkArchive) {
        if ($pkg.Url -notmatch '^https://api\.nuget\.org/v3-flatcontainer/microsoft\.web\.webview2/[0-9.]+/microsoft\.web\.webview2\.[0-9.]+\.nupkg$'){throw 'Unexpected SDK origin.'}
        $SdkArchive=Join-Path $scratch 'webview.nupkg'
        Invoke-WebRequest -Uri $pkg.Url -OutFile $SdkArchive -MaximumRedirection 0
    }
    if ((Get-FileHash -LiteralPath $SdkArchive -Algorithm SHA512).Hash -ne $pkg.Sha512){throw 'SDK verification failed.'}
    $sdk=Join-Path $scratch 'sdk'
    [IO.Compression.ZipFile]::ExtractToDirectory((Resolve-Path -LiteralPath $SdkArchive).Path,$sdk)
    foreach($name in 'LICENSE.txt','NOTICE.txt'){
        if ((Get-FileHash "$sdk/$name").Hash -ne (Get-FileHash "$root/Notices/WebView2/$name").Hash){throw "SDK notice mismatch: $name"}
    }
    Write-Host '[CONTEXT] Building the desktop host from source without personal profiles or game assets.'
    $project="$root/Desktop/Host/Ecc.Desktop.csproj"
    $env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
    & dotnet build $project -c Release "-p:WebViewSdk=$sdk" -o "$scratch/host" --nologo -v:q
    if ($LASTEXITCODE){throw 'Host build failed.'}
    $automation=Get-ChildItem -LiteralPath "$env:windir\Microsoft.NET\assembly\GAC_MSIL\System.Management.Automation" -Filter System.Management.Automation.dll -File -Recurse | Select-Object -First 1
    if(!$automation){throw 'Missing Windows PowerShell assembly.'}
    $sources='Diagnostics','ConfigFiles','LaunchTokens','UiTheme','Operations','PriorityLaunchJob','ManagedOutputCapture','BoundedLogReader' | ForEach-Object {Join-Path $root "Modules/$_.cs"}
    # Use the build SDK's deterministic compiler with the same .NET Framework
    # runtime references as Windows PowerShell 5.1. ECC users need no compiler.
    $sdkVersion=(& dotnet --version).Trim()
    $sdkLocation=@(& dotnet --list-sdks | Where-Object { $_.StartsWith($sdkVersion+' [') })
    if($sdkLocation.Count -ne 1 -or $sdkLocation[0] -notmatch '\[(.+)\]$'){throw 'Cannot locate the selected .NET build SDK.'}
    $compiler=Join-Path $Matches[1] "$sdkVersion/Roslyn/bincore/csc.dll"
    if(!(Test-Path -LiteralPath $compiler -PathType Leaf)){throw 'Repair the .NET build SDK. Its C# compiler is missing.'}
    $framework="$env:SystemRoot\Microsoft.NET\Framework64\v4.0.30319"
    $references='mscorlib','System','System.Core','System.Windows.Forms','System.Web.Extensions','System.Drawing','System.Xml','System.Data' |
        ForEach-Object {"/reference:$framework\$_.dll"}
    & dotnet $compiler /nologo /noconfig /nostdlib+ /target:library /optimize+ /deterministic+ /warnaserror+ "/out:$scratch/host/Ecc.ProfileTypes.dll" "/reference:$($automation.FullName)" $references $sources
    if($LASTEXITCODE){throw 'Desktop profile types build failed.'}
    $props=& dotnet msbuild $project -nologo -getProperty:Version,PackageVersion,EccManifestVersion,EccReleaseTag | ConvertFrom-Json
    $v=$props.Properties
    $binary=[Diagnostics.FileVersionInfo]::GetVersionInfo("$scratch/host/Ecc.Desktop.dll").ProductVersion
    if (!$binary -or $binary -cne $v.Version -or $binary -cne $v.PackageVersion -or $binary -cne $v.EccManifestVersion -or $v.EccReleaseTag -cne "v$binary"){throw 'Inconsistent release identity.'}
    & "$root/Desktop/Test-ReleaseFeed.ps1"
    foreach ($suite in "Verifier","Download","Startup") {
        & "$root/Desktop/Test-Update$suite.ps1"
        if ($LASTEXITCODE) { throw "Update $suite regression failed." }
    }
    & "$root/Tools/Test-EccUpdateTransaction.ps1"
    & node "$root/Desktop/Test-UpdateControls.cjs"
    if ($LASTEXITCODE){throw "Update control tests failed."}
    & node --check "$root/Desktop/Web/settings.js"
    if ($LASTEXITCODE){throw 'Settings syntax check failed.'}
    if($HostOutputDirectory){
        $output=[IO.Path]::GetFullPath($HostOutputDirectory)
        if($output.StartsWith('\\') -or (Test-Path -LiteralPath $output)){throw 'Choose a new local host output directory.'}
        [void][IO.Directory]::CreateDirectory($output)
        foreach($item in Get-ChildItem -LiteralPath "$scratch/host" -File){
            [IO.File]::Copy($item.FullName,(Join-Path $output $item.Name))
        }
    }
    Write-Host "[CONTEXT] Host, package and manifest properties agree with $($v.EccReleaseTag). No package was installed."
} catch {
    Write-Warning "[ERROR] Source check failed: $($_.Exception.Message)"
    throw
} finally {
    Write-Host "[PERF] Source check elapsed $($clock.ElapsedMilliseconds) ms"
}
