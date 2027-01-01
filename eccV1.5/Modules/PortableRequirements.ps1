# Windows PowerShell 5.1 bootstrap. No dependency on the runtime being installed.
function Initialize-EccPortableRequirements {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Root,[switch]$Offline,[scriptblock]$Progress,[scriptblock]$SetupProgress)
    $ErrorActionPreference='Stop'
    # A standalone WinPS bootstrap may inherit a PowerShell Core module path.
    # Verify archives without relying on optional module autoloading.
    function Get-EccArchiveDigest([string]$Path) {
        $algorithm=[Security.Cryptography.SHA512]::Create()
        try {
            $stream=[IO.File]::OpenRead($Path)
            try { return [BitConverter]::ToString($algorithm.ComputeHash($stream)).Replace('-','') }
            finally { $stream.Dispose() }
        } finally { $algorithm.Dispose() }
    }
    # Critical binaries are pinned independently of the installation receipt.
    # Retain the inexpensive size check for the rest of the runtime tree.
    function Test-EccRequiredPayload($Group,[string]$Folder) {
        foreach ($required in $Group.Required) {
            $path=Join-Path $Folder $required
            if (![IO.File]::Exists($path) -or
                (Get-EccArchiveDigest $path) -ne $Group.RequiredSha512.$required) { return $false }
        }
        return $true
    }
    function Report-SetupStage([int]$Percent,[string]$Detail) {
        if ($SetupProgress) { $null = & $SetupProgress $Percent $Detail }
    }
    Report-SetupStage 10 'Checking the portable requirements manifest'
    $rootPath=[IO.Path]::GetFullPath($Root)
    if ($rootPath.StartsWith('\\') -or [IO.DriveInfo]::new([IO.Path]::GetPathRoot($rootPath)).DriveType -eq 'Network') {
        throw 'Copy ECC to a local drive. Fixed WebView2 cannot run from a network share.'
    }
    if (![Environment]::Is64BitOperatingSystem -or ($env:PROCESSOR_ARCHITECTURE -eq 'ARM64')) {
        throw 'This ECC distribution requires Windows x64.'
    }
    $base=Join-Path $rootPath 'Requirements'
    # This installer runs before ECC's runtime or shared managed types exist.
    function Assert-RequirementStorage([string]$path){
        $canonical=[IO.Path]::GetFullPath($path)
        if(!$canonical.StartsWith($base+'\',[StringComparison]::OrdinalIgnoreCase) -or $canonical.Substring($base.Length).Contains(':')){
            throw 'Portable runtime storage must stay under Requirements.'
        }
        for($item=$canonical;$item;$item=[IO.Path]::GetDirectoryName($item)){
            try{if([IO.File]::GetAttributes($item) -band [IO.FileAttributes]::ReparsePoint){throw 'Portable runtime storage cannot use redirected paths.'}}
            catch [IO.DirectoryNotFoundException],[IO.FileNotFoundException]{}
        }
    }
    function Assert-EccRuntimeRecoveryTree([string]$Existing,[string]$Payload){
        # A repair moves the entire old tree. The freshly verified package,
        # never a local index, defines which paths belong in that recovery.
        $pending=[Collections.Generic.Stack[string]]::new()
        $pending.Push($Existing)
        while($pending.Count){
            foreach($entry in [IO.Directory]::EnumerateFileSystemEntries($pending.Pop())){
                $relative=$entry.Substring($Existing.Length+1)
                $expected=[IO.Path]::Combine($Payload,$relative)
                $attributes=[IO.File]::GetAttributes($entry)
                if($attributes -band [IO.FileAttributes]::ReparsePoint){
                    throw 'Runtime repair refused. A link was found in the existing runtime. Leave it in place and review the installation.'
                }
                if($attributes -band [IO.FileAttributes]::Directory){
                    if(![IO.Directory]::Exists($expected)){throw 'Runtime repair refused. An unrelated folder would enter recovery.'}
                    $pending.Push($entry)
                }elseif(![IO.File]::Exists($expected) -or (Get-Item -LiteralPath $entry -Force -ErrorAction Stop).LinkType){
                    throw 'Runtime repair refused. An unrelated or linked file would enter recovery.'
                }
            }
        }
    }
    $manifest=Join-Path $base 'Windows-x64.json'
    Assert-RequirementStorage $manifest
    $spec=Get-Content -LiteralPath $manifest -Raw | ConvertFrom-Json
    if ($spec.Architecture -ne 'win-x64' -or $spec.Groups.Count -ne 3 -or
        $spec.Groups[0].Folder -notlike 'DotNet/*' -or $spec.Groups[1].Folder -notlike 'WebView2/SDK/*' -or
        $spec.Groups[2].Folder -notlike 'WebView2/Runtime/*') { throw 'Invalid ECC requirements manifest.' }
    $downloads=Join-Path $base 'Downloads'
    $staging=Join-Path $base 'Staging'
    foreach ($dir in $downloads,$staging) { Assert-RequirementStorage $dir; [void][IO.Directory]::CreateDirectory($dir) }
    Assert-RequirementStorage (Join-Path $staging 'setup.lock')
    $lock=[IO.File]::Open((Join-Path $staging 'setup.lock'),'OpenOrCreate','ReadWrite','None')
    $work=Join-Path $staging ([guid]::NewGuid().ToString('N'))
    $installed=0
    $paths=@()
    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        foreach ($group in $spec.Groups) {
            if ($group.Folder -notmatch '^(DotNet|WebView2/(Runtime|SDK))/[0-9]+(\.[0-9]+){2,3}$') { throw 'Invalid runtime folder.' }
            if (!$group.Required -or !$group.RequiredSha512) { throw 'Missing ECC prerequisite integrity manifest.' }
            foreach ($required in $group.Required) {
                if ($required -notmatch '^[a-z0-9._-]+(/[a-z0-9._-]+)*$' -or $required.Split('/') -contains '..' -or
                    $group.RequiredSha512.$required -notmatch '^[a-f0-9]{128}$') { throw 'Invalid ECC prerequisite file or digest.' }
            }
            $target=Join-Path $base $group.Folder
            Assert-RequirementStorage $target
            $part=$paths.Count
            $label=@('.NET and ASP.NET Core','WebView2 components','WebView2 browser runtime')[$part]
            $start=@(11,33,43)[$part]
            $end=@(32,42,78)[$part]
            $paths+=$target
            Report-SetupStage $start "Checking $label"
            if ($Progress) { & $Progress ($paths.Count+14) ("Checking " + $group.Folder) }
            $receipt=Join-Path $target '.ecc-files.json'
            Assert-RequirementStorage $receipt
            $key=$group.Packages.Sha512 -join '/'
            $ready=$false
            if ([IO.File]::Exists($receipt)) {
                try {
                    $index=[IO.File]::ReadAllText($receipt) | ConvertFrom-Json
                    $ready=($index.Key -eq $key -and $index.Files.Count -gt 0)
                    foreach ($item in $index.Files) {
                        if($item.Path -isnot [string] -or [IO.Path]::IsPathRooted($item.Path) -or
                           $item.Path -match '[:*?"<>|]|(?:^|[\\/])\.\.?(?:[\\/]|$)|[. ](?:[\\/]|$)'){$ready=$false;break}
                        $file=[IO.FileInfo]::new([IO.Path]::Combine($target,$item.Path))
                        if (!$file.Exists -or $file.Length -ne $item.Size) { $ready=$false; break }
                    }
                    if ($ready) { $ready=Test-EccRequiredPayload $group $target }
                } catch { $ready=$false }
            }
            if ($ready) {
                Report-SetupStage $end "$label verified"
                continue
            }
            Assert-RequirementStorage $work
            [void][IO.Directory]::CreateDirectory($work)
            $payload=Join-Path $work 'payload'
            $slot=0
            foreach ($pkg in $group.Packages) {
                $uri=[uri]$pkg.Url
                if ($uri.Scheme -ne 'https' -or $uri.Host -notin 'builds.dotnet.microsoft.com','api.nuget.org','msedge.sf.dl.delivery.mp.microsoft.com' -or $pkg.Sha512 -notmatch '^[0-9a-f]{128}$') { throw 'Invalid prerequisite source.' }
                $name=[IO.Path]::GetFileName($uri.AbsolutePath)
                $archive=Join-Path $downloads $name
                Assert-RequirementStorage $archive
                $package=if ($name -like 'windowsdesktop-*') { '.NET Desktop runtime' }
                    elseif ($name -like 'aspnetcore-*') { 'ASP.NET Core runtime' }
                    else { $label }
                $size=($end-$start-2)/$group.Packages.Count
                $from=$start+1+[int][math]::Floor($slot*$size)
                $to=$start+[int][math]::Floor((++$slot)*$size)
                if ([IO.File]::Exists($archive)) { Report-SetupStage $from "Checking cached $package integrity" }
                if (![IO.File]::Exists($archive) -or (Get-EccArchiveDigest $archive) -ne $pkg.Sha512) {
                    if ($Offline) { throw "Verified offline package unavailable: $name" }
                    if ($Progress) { & $Progress ($paths.Count+14) "Downloading $name" }
                    $partial=Join-Path $work "$name.part"
                    Report-SetupStage $from "Downloading $package"
                    $client=[Net.WebClient]::new()
                    try {
                        if (!$SetupProgress) { $client.DownloadFile($uri,$partial) }
                        else {
                            # Keep callbacks on this PowerShell thread. The splash has its own UI thread.
                            $source=$client.OpenRead($uri)
                            try {
                                $total=[long]$client.ResponseHeaders['Content-Length']
                                $received=0L
                                $buffer=[byte[]]::new(128KB)
                                $clock=[Diagnostics.Stopwatch]::StartNew()
                                $destination=[IO.File]::Create($partial)
                                try {
                                    while (($read=$source.Read($buffer,0,$buffer.Length)) -gt 0) {
                                        $destination.Write($buffer,0,$read)
                                        $received+=$read
                                        if ($clock.ElapsedMilliseconds -lt 125) { continue }
                                        $clock.Restart()
                                        $percent=$from
                                        $amount='{0:N1} MiB' -f ($received/1MB)
                                        if ($total -gt 0) {
                                            $percent+=[int][math]::Floor(($to-$from-1)*[math]::Min(1.0,($received/$total)))
                                            $amount+=' of {0:N1} MiB' -f ($total/1MB)
                                        }
                                        Report-SetupStage $percent "Downloading $package  $amount"
                                    }
                                } finally { $destination.Dispose() }
                            } finally { $source.Dispose() }
                        }
                    } finally { $client.Dispose() }
                    Report-SetupStage ($to-1) "Verifying $package download"
                    if ((Get-EccArchiveDigest $partial) -ne $pkg.Sha512) { throw "Download failed integrity check: $name" }
                    if ([IO.File]::Exists($archive)) { [IO.File]::Move($archive,(Join-Path $work "$name.invalid")); [IO.File]::Move($partial,$archive) }
                    else { [IO.File]::Move($partial,$archive) }
                }
                if ($Progress) { & $Progress ($paths.Count+14) ("Installing " + $group.Folder) }
                Report-SetupStage $to "Installing $package locally"
                if ($name.EndsWith('.cab')) {
                    & "$env:SystemRoot\System32\expand.exe" $archive '-F:*' $work | Out-Null
                    if ($LASTEXITCODE -ne 0) { throw "WebView2 extraction failed ($LASTEXITCODE)." }
                    [IO.Directory]::Move((Join-Path $work ([IO.Path]::GetFileNameWithoutExtension($name))),$payload)
                } else {
                    [IO.Compression.ZipFile]::ExtractToDirectory($archive,$payload)
                }
            }
            Report-SetupStage ($end-1) "Verifying installed $label files"
            if (!(Test-EccRequiredPayload $group $payload)) { throw "Runtime integrity check failed before installation: $label" }
            $files=foreach ($file in [IO.DirectoryInfo]::new($payload).EnumerateFiles('*','AllDirectories')) {
                @{Path=$file.FullName.Substring($payload.Length+1);Size=$file.Length}
            }
            $json=@{Key=$key;Files=@($files)} | ConvertTo-Json -Depth 4 -Compress
            [IO.File]::WriteAllText((Join-Path $payload '.ecc-files.json'),$json)
            Assert-RequirementStorage $target
            [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($target))
            $backup=Join-Path $staging ([guid]::NewGuid().ToString('N')+'.previous')
            if ([IO.Directory]::Exists($target)) {
                Assert-EccRuntimeRecoveryTree $target $payload
                [IO.Directory]::Move($target,$backup)
            }
            try { [IO.Directory]::Move($payload,$target) }
            catch {
                if ([IO.Directory]::Exists($backup)) { [IO.Directory]::Move($backup,$target) }
                throw
            }
            if ([IO.Directory]::Exists($backup)) {
                Write-Verbose "Previous runtime retained for recovery in $backup"
            }
            $installed++
            Report-SetupStage $end "$label ready"
        }
        Report-SetupStage 79 'All portable requirements are ready'
        [pscustomobject]@{DotNet=Join-Path $paths[0] 'dotnet.exe';WebViewSdk=$paths[1];BrowserExecutableFolder=$paths[2];Installed=$installed}
    } finally {
        $lock.Dispose()
        if ([IO.Directory]::Exists($work) -and [IO.Path]::GetDirectoryName($work) -eq $staging) {
            Assert-RequirementStorage $work
            Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}
