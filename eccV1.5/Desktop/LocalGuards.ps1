function Refuse([string]$message){throw [IO.InvalidDataException]::new($message)}
function LocalPath([string]$path){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    if($path -notmatch '^[a-z]:[\\/]' -or $path.Substring(2) -match '[:*?"<>|\x00-\x1f]' -or
       [IO.DriveInfo]::new($path.Substring(0,1)).DriveType -ne 'Fixed'){Refuse 'Server Control requires a local fixed drive.'}
    $full=[IO.Path]::GetFullPath($path)
    $part=$full.Substring(0,3)
    foreach($segment in $full.Substring(3).Split('\')){
        if(!$segment){continue}
        $part=[IO.Path]::Combine($part,$segment)
        if(([IO.Directory]::Exists($part) -or [IO.File]::Exists($part)) -and
            ([IO.File]::GetAttributes($part) -band [IO.FileAttributes]::ReparsePoint)){Refuse 'Select a local path without links or junctions.'}
    }
    return $full

    }catch{$eccFailed=$true;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'LocalPath' $eccSpan $eccFailed}
    }
}
