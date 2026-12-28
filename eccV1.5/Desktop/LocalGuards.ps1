function Refuse([string]$message){throw [IO.InvalidDataException]::new($message)}

# File.Exists and Directory.Exists both return false for denied access. During a
# requested Verify or Join this can send someone to regenerate an existing file.
# Check attributes only after LocalPath has rejected remote and linked paths.
# Discovery still uses its cheap, best-effort checks for optional candidates.
function Test-EccLocalEntry([string]$Path,[switch]$Directory){
    try{
        $attributes=[IO.File]::GetAttributes($Path)
        if($attributes -band [IO.FileAttributes]::ReparsePoint){Refuse 'Select a local path without links or junctions.'}
        if([bool]($attributes -band [IO.FileAttributes]::Directory) -ne $Directory.IsPresent){
            throw [IO.IOException]::new('Wrong local entry type.')
        }
        return $true
    }catch{
        if((Get-EccLocalFailureKind $_.Exception) -eq 'missing'){return $false}
        throw
    }
}

# PowerShell wraps exceptions from .NET calls. Classify their cause without
# reading the message, which can contain an absolute path or a config value.
function Get-EccLocalFailureKind([Exception]$Exception){
    $cause=$Exception.GetBaseException()
    if($cause -is [UnauthorizedAccessException] -or $cause -is [Security.SecurityException]){return 'denied'}
    if($cause -is [IO.FileNotFoundException] -or $cause -is [IO.DirectoryNotFoundException]){return 'missing'}
    if($cause -is [IO.InvalidDataException] -or $cause -is [ArgumentException] -or
       $cause -is [NotSupportedException] -or $cause -is [IO.PathTooLongException]){return 'unsafe'}
    return 'unreadable'
}
function LocalPath([string]$path,[switch]$DiscoveryCandidate){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    if($path -notmatch '^[a-z]:[\\/]' -or $path.Substring(2) -match '[:*?"<>|\x00-\x1f]' -or
       [IO.DriveInfo]::new($path.Substring(0,1)).DriveType -ne 'Fixed'){
        if($DiscoveryCandidate){return}
        Refuse 'Server Control requires a local fixed drive.'
    }
    $full=[IO.Path]::GetFullPath($path)
    $part=$full.Substring(0,3)
    foreach($segment in $full.Substring(3).Split('\')){
        if(!$segment){continue}
        $part=[IO.Path]::Combine($part,$segment)
        if(([IO.Directory]::Exists($part) -or [IO.File]::Exists($part)) -and
            ([IO.File]::GetAttributes($part) -band [IO.FileAttributes]::ReparsePoint)){
            if($DiscoveryCandidate){return}
            Refuse 'Select a local path without links or junctions.'
        }
    }
    return $full

    }catch{
        # A rejected optional PATH entry is not a failed operator selection.
        # Still count and time it, just like the explicit skips above.
        if($DiscoveryCandidate){return}
        $eccFailed=$_
        throw
    }
    finally{
        if($script:eccWork){Complete-EccSpan 'LocalPath' $eccSpan $eccFailed}
    }
}
