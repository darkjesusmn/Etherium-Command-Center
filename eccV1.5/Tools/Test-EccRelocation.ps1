#requires -Version 7.0
[CmdletBinding()]
param([switch]$NativeSmoke,[ValidateSet("Preview","Phase3")][string]$PackageFolder="Preview")
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
if($root.StartsWith('\\')){throw 'Use a local desktop build.'}
$clock=[Diagnostics.Stopwatch]::StartNew()
$base=Join-Path $root ('Packaging/move-'+[guid]::NewGuid().ToString('N').Substring(0,10))
$first=Join-Path $base 'First install'
$second=Join-Path $base 'Moved [ECC] café'
$third=Join-Path $base 'Final & portable'
if(Test-Path -LiteralPath $base){throw 'Fixture collision.'}
try {
    Write-Host '[DEBUG] Extracting the offline build into a disposable local directory.'
    [IO.Compression.ZipFile]::ExtractToDirectory("$root/Packaging/$PackageFolder/eccV1.5-Portable-Preview-Offline.zip",$first)
    foreach($item in Get-ChildItem -LiteralPath $first -File -Recurse){
        $name=[IO.Path]::GetRelativePath($first,$item.FullName)
        if($name -notmatch '\.(ps1|psm1|json|js|html|cmd|bat|css|cs|svg)$|^(Desktop\\Host\\bin\\Portable\\Ecc\..*\.dll|Start ECC Preview\.exe)$'){continue}
        $bytes=[IO.File]::ReadAllBytes($item.FullName)
        $raw=[Text.Encoding]::UTF8.GetString($bytes).Replace("`0",'')
        if($raw.Contains($root,[StringComparison]::OrdinalIgnoreCase) -or $raw -match '(?i)\b[a-z]:[\\/]+Users[\\/]|[a-z]:[\\/][^\x00\r\n]{1,200}\.pdb\b'){throw "Machine-specific reference in $name"}
    }
    $previous=$first
    foreach($dir in $first,$second,$third){
        if($dir -ne $first){
            # WebView2 child processes can hold their cache briefly after the host exits.
            for($i=0;;$i++){
                try{[IO.Directory]::Move($previous,$dir);break}
                catch{if($i -ge 40){throw};Start-Sleep -Milliseconds 250}
            }
        }
        . "$dir/Modules/PortableRequirements.ps1"
        $runtime=Initialize-EccPortableRequirements -Root $dir -Offline
        $expected=if($dir -eq $first){3}else{0}
        if($runtime.Installed -ne $expected){throw "Unexpected install count $($runtime.Installed) at $dir"}
        foreach($path in $runtime.DotNet,$runtime.WebViewSdk,$runtime.BrowserExecutableFolder){
            if(!$path.StartsWith("$dir\",[StringComparison]::OrdinalIgnoreCase) -or !(Test-Path -LiteralPath $path)){throw 'Runtime escaped the current root'}
        }
        $list=& "$env:SystemRoot/System32/WindowsPowerShell/v1.0/powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "$dir/Desktop/ProfileBridge.ps1" -Root $dir -Action List
        $reply=$list | ConvertFrom-Json
        if($LASTEXITCODE -or !$reply.ok -or !$reply.defaults){throw "Packaged profile defaults failed: $($reply.error)"}
        # The full native fixture creates a fake game inside the app. Managed
        # BAT generation intentionally refuses shell metacharacters in game paths.
        $native=$NativeSmoke -and $dir -ne $third
        if($native){
            $start=[Diagnostics.ProcessStartInfo]::new("$dir/Start ECC Preview.exe",'--smoke')
            $start.WorkingDirectory=$base
            $start.UseShellExecute=$false
            $start.RedirectStandardError=$true
            $start.RedirectStandardOutput=$true
            $process=[Diagnostics.Process]::Start($start)
            $errors=$process.StandardError.ReadToEndAsync()
            $output=$process.StandardOutput.ReadToEndAsync()
            if(!$process.WaitForExit(240000)){throw "Native smoke timed out, inspect fixture PID $($process.Id)"}
            if($process.ExitCode -or !(Test-Path -LiteralPath "$dir/Docs/eccV1.5-Phase3/Dashboard-WebView2.png")){throw "Native smoke failed: $($errors.Result)"}
            foreach($line in $output.Result.Split("`n")){
                if($line -match 'Frame intervals in ms (\{[a-zA-Z0-9":,. ]+\})'){Write-Host "[PERF] WebView2 frame intervals $($Matches[1])"}
            }
            $process.Dispose()
        }
        Write-Host "[CONTEXT] $dir loaded packaged defaults. Runtime installs $expected. Native smoke $native."
        $previous=$dir
    }
    if([IO.Directory]::Exists($first)){throw 'The old root was recreated.'}
    if((Resolve-Path -LiteralPath $base).Path -eq $base -and (Split-Path $base -Leaf) -match '^move-[0-9a-f]{10}$'){
        for($i=0;;$i++){
            try{Remove-Item -LiteralPath $base -Recurse -Force -ErrorAction Stop;break}
            catch{if($i -ge 40){throw};Start-Sleep -Milliseconds 250}
        }
    }
}catch{Write-Warning "[ERROR] Inspect $base. $($_.Exception.Message)";throw}
finally{Write-Host "[PERF] Relocation test elapsed $($clock.ElapsedMilliseconds) ms"}
