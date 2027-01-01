[CmdletBinding()]
param([switch]$IncludeDownloads,[switch]$Both,[ValidateSet("Preview","Phase3")][string]$PackageFolder="Preview")
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
if ($root.StartsWith('\\')) {throw 'Local desktop build required.'}
$desktop=Join-Path $root 'Desktop'
$hostProject=Join-Path $desktop 'Host\Ecc.Desktop.csproj'
$launcher=Join-Path $desktop 'Start ECC Preview.exe'
$icon=Join-Path $root 'Config\Branding\ECC.ico'
$env:DOTNET_CLI_HOME=Join-Path $desktop 'Host\obj\cli'
$env:DOTNET_CLI_TELEMETRY_OPTOUT='1'
$env:DOTNET_GENERATE_ASPNET_CERTIFICATE='false'
$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
& dotnet build $hostProject -c Release --nologo -v:q -o (Join-Path $desktop 'Host\bin\Portable')
if ($LASTEXITCODE) {throw 'Desktop host build failed.'}
# Build existing Windows PowerShell types once instead of compiling on each profile request.
$automation=Get-ChildItem -LiteralPath "$env:windir\Microsoft.NET\assembly\GAC_MSIL\System.Management.Automation" -Filter System.Management.Automation.dll -File -Recurse | Select-Object -First 1
if(!$automation){throw 'Missing Windows PowerShell assembly.'}
$types=Join-Path $desktop 'Host\bin\Portable\Ecc.ProfileTypes.dll'
& "$env:SystemRoot\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:library /optimize+ "/out:$types" "/reference:$($automation.FullName)" /reference:System.Windows.Forms.dll,System.Web.Extensions.dll,System.Core.dll,System.Drawing.dll (Join-Path $root Modules\Diagnostics.cs) (Join-Path $root Modules\ConfigFiles.cs) (Join-Path $root Modules\LaunchTokens.cs) (Join-Path $root Modules\UiTheme.cs) (Join-Path $root Modules\Operations.cs) (Join-Path $root Modules\PriorityLaunchJob.cs) (Join-Path $root Modules\ManagedOutputCapture.cs) (Join-Path $root Modules\BoundedLogReader.cs)
if ($LASTEXITCODE) {throw 'Desktop profile types build failed.'}
& "$env:SystemRoot\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:winexe /platform:x64 /reference:System.Windows.Forms.dll "/win32icon:$icon" "/out:$launcher" (Join-Path $desktop 'PreviewLauncher.cs')
if ($LASTEXITCODE) { throw 'Bootstrap build failed.' }
$verify=Join-Path $PSScriptRoot 'Test-EccPreviewPackage.ps1'
. "$PSScriptRoot\PreviewCatalogAssets.ps1"
$null=Get-PreviewCatalogAssets -Root $root -Prepare
# Share the compiler outputs across both variants, including non-deterministic Framework binaries.
$variants=if($Both){$false,$true}else{[bool]$IncludeDownloads}
foreach($withDownloads in $variants){
    $files=@(& $verify -ListFiles)
    $name='eccV1.5-Portable-Preview'
    foreach ($item in 'Desktop\Start ECC Preview.exe','Desktop\StartingEcc.cs','Desktop\Host\bin\Portable\Ecc.Desktop.dll') {
        if ($files -notcontains $item) { throw "Missing preview package entry: $item" }
    }
    if ($withDownloads) {
        $name+='-Offline'
        $spec=Get-Content -LiteralPath (Join-Path $root 'Requirements\Windows-x64.json') -Raw|ConvertFrom-Json
        foreach ($pkg in $spec.Groups.Packages) {
            $file='Requirements\Downloads\'+[IO.Path]::GetFileName(([uri]$pkg.Url).AbsolutePath)
            if ((Get-FileHash -LiteralPath (Join-Path $root $file) -Algorithm SHA512).Hash -ne $pkg.Sha512) {throw "Archive mismatch: $file"}
            $files+=$file
        }
    }
    $folder=Join-Path $root "Packaging\$PackageFolder"
    [void][IO.Directory]::CreateDirectory($folder)
    Add-Type -AssemblyName System.IO.Compression.FileSystem,System.IO.Compression
    $path=Join-Path $folder ($name+'.zip')
    $candidateId=[guid]::NewGuid().ToString('N')
    $temp=$path+'.'+$candidateId
    $zip=[IO.Compression.ZipFile]::Open($temp,'Create')
    try {
        foreach ($file in $files) {
            $dest=if ($file -eq 'Desktop\Start ECC Preview.exe') {'Start ECC Preview.exe'} else {$file.Replace('\','/')}
            $level=if ($file -like 'Requirements\Downloads\*') {'NoCompression'} else {'Optimal'}
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip,(Join-Path $root $file),$dest,$level)
        }
    } finally { $zip.Dispose() }
    $variant=if($withDownloads){'Offline'}else{'Portable'}
    & $verify -PackageFolder $PackageFolder -Variant $variant -CandidateId $candidateId | Out-Host
    Move-Item -LiteralPath $temp -Destination $path -Force
    Get-Item -LiteralPath $path | Select-Object Name,Length
}
