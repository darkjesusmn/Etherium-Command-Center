param([string]$PortableRoot,[switch]$StorageOnly)

# Check the script location and existing profile claims before creating even
# a startup log. Use lexical comparisons for missing game directories.
function Assert-EccStoragePath([string]$Path){
    if($Path -notmatch '^[a-z]:[\\/]' -or $Path.Substring(2) -match '[:*?"<>|\x00-\x1f]' -or
       [IO.DriveInfo]::new($Path.Substring(0,1)).DriveType -ne 'Fixed'){throw 'Use a fixed local ECC folder.'}
    $full=[IO.Path]::GetFullPath($Path)
    $current=$full.Substring(0,3)
    foreach($part in $full.Substring(3).Split('\')){
        if(!$part){continue}
        $current=[IO.Path]::Combine($current,$part)
        try{$attr=[IO.File]::GetAttributes($current)}
        catch [IO.FileNotFoundException]{break}
        catch [IO.DirectoryNotFoundException]{break}
        if($attr -band [IO.FileAttributes]::ReparsePoint){throw 'ECC storage must not pass through a link.'}
    }
}
function Assert-EccGameSeparation([string]$Base,$Profile){
    $prefix=$Base.TrimEnd('\')+'\'
    $reserved='Config','Profiles','Logs','Backups','Exports','Desktop','Requirements','Modules','Tools','Notices','Packaging','Artwork','Layouts'
    $gameFolder=$null
    foreach($key in 'FolderPath','WorkingDirectory','Executable','BackupDir','ConfigRoot','ConfigRoots',
        'ServerLogRoot','ServerLogPath','ServerLogFile','FikaLogPath','SavePath','WorldPath','SaveDirectory','WorldDirectory'){
        $value=if($Profile -is [Collections.IDictionary]){$Profile[$key]}elseif($Profile.PSObject.Properties[$key]){$Profile.PSObject.Properties[$key].Value}
        if($key -eq 'FolderPath' -and ($value -isnot [string] -or !$value.Trim())){throw 'Check the saved game folder before starting ECC.'}
        foreach($field in @($value)){
            if($null -eq $field){continue}
            if($field -isnot [string]){throw 'Check the saved game paths before starting ECC.'}
            if(!$field.Trim()){continue}
            $path=[Environment]::ExpandEnvironmentVariables($field)
            # NewestFile profiles may use a wildcard leaf. Only its parent claims storage.
            if($key -in 'ServerLogFile','ServerLogPath'){$path=$path -replace '[*?](?=[^\\/]*\z)','_'}
            if($gameFolder -and ![IO.Path]::IsPathRooted($path)){$path=[IO.Path]::Combine($gameFolder,$path)}
            if($path -notmatch '^[a-z]:[\\/]' -or $path.Substring(2) -match '[:%*?"<>|\x00-\x1f]' -or
               ($path -split '[\\/]' | Where-Object {$_ -notin '.','..' -and $_ -match '[. ]$'})){
                throw 'Use fully qualified local game folders without ambiguous names.'
            }
            $path=[IO.Path]::GetFullPath($path).TrimEnd('\')
            if($key -in 'Executable','ServerLogPath','ServerLogFile','FikaLogPath'){$path=[IO.Path]::GetDirectoryName($path)}
            if(!$path -or $path.Length -le 3){throw 'Use a dedicated game folder.'}
            if($path -match '~[0-9]'){throw 'Select the long folder name for the game.'}
            Assert-EccStoragePath $path
            if($key -eq 'FolderPath'){$gameFolder=$path}
            $dir=$path.TrimEnd('\')+'\'
            if($prefix.StartsWith($dir,[StringComparison]::OrdinalIgnoreCase) -or
               ($dir.StartsWith($prefix,[StringComparison]::OrdinalIgnoreCase) -and $dir.Substring($prefix.Length).Split('\')[0] -in $reserved)){
                throw 'Separate game folders from ECC storage before continuing.'
            }
        }
    }
}
function Assert-EccPortableStorage([string]$Base){
    Assert-EccStoragePath $Base
    $base=[IO.Path]::GetFullPath($Base).TrimEnd('\')
    # PowerShell linguistic comparisons can equate distinct Windows paths.
    if(![string]::Equals($base,[IO.Path]::GetDirectoryName($PSScriptRoot),[StringComparison]::OrdinalIgnoreCase)){throw 'Use the portable root that contains this worker.'}
    foreach($part in 'Profiles','Logs','Requirements','Config','Backups','Exports','Desktop','Modules','Tools'){
        Assert-EccStoragePath ([IO.Path]::Combine($base,$part))
    }
    $profiles=[IO.Path]::Combine($base,'Profiles')
    try{$null=[IO.File]::GetAttributes($profiles)}
    catch [IO.DirectoryNotFoundException]{return}
    catch [IO.FileNotFoundException]{return}
    foreach($file in [IO.Directory]::EnumerateFiles($profiles,'*.json')){
        Assert-EccStoragePath $file
        try{
            if([IO.FileInfo]::new($file).Length -gt 8MB){throw 'Oversized profile.'}
            $entry=ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($file)) -ErrorAction Stop
            if($entry -isnot [pscustomobject]){throw 'Invalid profile.'}
        }catch{throw 'Cannot verify a saved profile. Check its format and access.'}
        Assert-EccGameSeparation $base $entry
    }
}
if($PSBoundParameters.ContainsKey('PortableRoot')){
    Assert-EccPortableStorage $PortableRoot
    if(!$StorageOnly){
        $workerTemp=[IO.Path]::Combine($PortableRoot,'Requirements\Temp')
        Assert-EccStoragePath $workerTemp
        $null=[IO.Directory]::CreateDirectory($workerTemp)
        Assert-EccStoragePath $workerTemp
        foreach($key in 'TEMP','TMP'){
            $original=[Environment]::GetEnvironmentVariable($key)
            if(![string]::Equals($original,$workerTemp,[StringComparison]::OrdinalIgnoreCase)){
                [Environment]::SetEnvironmentVariable("ECC_ORIGINAL_$key",$original)
                [Environment]::SetEnvironmentVariable($key,$workerTemp)
            }
        }
    }
}
if($StorageOnly){return}

# Keep only fixed operation labels and numeric totals. The native host owns journal I/O.
$script:eccWork=@{}
[AppDomain]::CurrentDomain.SetData('Ecc.WorkerTiming',$script:eccWork)
function Complete-EccSpan([string]$Name,[Diagnostics.Stopwatch]$Clock,$Failed) {
    try{
        $elapsed=$Clock.Elapsed.TotalMilliseconds
        $stat=$script:eccWork[$Name]
        if(!$stat){$stat=@{calls=0;errors=0;ms=0.0};$script:eccWork[$Name]=$stat}
        $stat.calls++
        # An exception can include the entire script, private paths or a
        # credential. Keep only a fixed classification and a numeric position.
        # Older module probes supply a boolean and still share these totals.
        if($Failed){
            $stat.errors++
            if($Failed -is [System.Management.Automation.ErrorRecord]){
                $cause=$Failed.Exception.GetBaseException()
                $stat.failure=if($cause -is [UnauthorizedAccessException]){'denied'}
                    elseif($cause -is [IO.FileNotFoundException] -or $cause -is [IO.DirectoryNotFoundException]){'missing'}
                    elseif($cause -is [OperationCanceledException]){'cancelled'}
                    elseif($cause -is [TimeoutException]){'timeout'}
                    elseif($cause -is [IO.InvalidDataException] -or $cause -is [FormatException]){'invalid'}
                    elseif($cause -is [IO.IOException]){'io'}
                    else{'exception'}
                $stat.line=[int]$Failed.InvocationInfo.ScriptLineNumber
            }
        }
        $stat.ms+=$elapsed
    }catch{
        # A diagnostic error must never change the result of the operation.
        $script:eccWork['InstrumentationFailure']=@{calls=1;errors=1;ms=0}
    }
}
# Only the dedicated desktop worker process installs this collector. Shared
# modules still load independently when imported by the legacy shell.
[AppDomain]::CurrentDomain.SetData('Ecc.ModuleTiming',{
    param($name,$clock,$failed)
    Complete-EccSpan $name $clock $failed
})
