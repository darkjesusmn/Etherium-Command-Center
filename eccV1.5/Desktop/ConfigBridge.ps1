[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('List','Read','Parse','Save','History','Preview','Revert','Session')][string]$Action,
    [Parameter(Mandatory)][string]$Root
)
# Only the native host supplies Root. Each request resolves the profile and its
# current file list afresh. Never treat a browser value as a filesystem path.
$ErrorActionPreference='Stop'
. "$PSScriptRoot\WorkerTiming.ps1"
$eccWorkerClock=[Diagnostics.Stopwatch]::StartNew()
$eccSetupMs=$null
$WarningPreference='SilentlyContinue'
$InformationPreference='SilentlyContinue'
$utf8=[Text.UTF8Encoding]::new($false)
[Console]::InputEncoding=$utf8
[Console]::OutputEncoding=$utf8

function Reject([string]$Message){throw [IO.InvalidDataException]::new($Message)}
function LocalFolder([string]$candidate){
    if($candidate -notmatch '^[a-z]:[\\/]' -or $candidate.Substring(2) -match '[:*?"<>|\x00-\x1f]' -or
       [IO.DriveInfo]::new($candidate.Substring(0,1)).DriveType -ne 'Fixed'){return}
    $folder=[IO.DirectoryInfo]::new([IO.Path]::GetFullPath($candidate))
    if(!$folder.Parent){return}
    # Walk from the drive down so even checking a child does not traverse a linked parent.
    $parents=[Collections.Generic.Stack[IO.DirectoryInfo]]::new()
    for($item=$folder;$item;$item=$item.Parent){
        $parents.Push($item)
    }
    while($parents.Count){
        $item=$parents.Pop()
        if(!$item.Exists -or ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)){return}
    }
    $folder.FullName.TrimEnd('\','/')
}
function ReadProfile {
    $profileDir=LocalFolder ([IO.Path]::Combine($Root,'Profiles'))
    if(!$profileDir){Reject 'Open a saved local profile first.'}
    $found=$null
    $pendingOwners=@{}
    if($Action -eq 'Revert'){
        foreach($owner in $request.activeOwners){$pendingOwners[$owner]=$true}
    }
    foreach($file in [IO.DirectoryInfo]::new($profileDir).EnumerateFiles('*.json')){
        # Match ProfileBridge eligibility. Keep identity and revision failures outside this catch.
        try{
            if(($file.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $file.Length -gt 1MB){continue}
            $source=[Ecc.ConfigFiles]::Read($file.FullName,$null)
            if(!$source.Text.TrimStart().StartsWith('{')){continue}
            $p=ConvertFrom-Json -InputObject $source.Text
        }catch{continue}
        if($p.Prefix -isnot [string]){continue}
        if($pendingOwners.ContainsKey($p.Prefix)){
            if(!$pendingOwners[$p.Prefix]){Reject 'Duplicate running profile. Resolve the profile conflict before restoring.'}
            $pendingOwners[$p.Prefix]=$false
            # Resolve the same config inventory the sibling's editor would use.
            # File IDs are case-sensitive hashes. Compare the actual Windows paths.
            $ownerProfile=@{KnownGame=$p.KnownGame;GameName=$p.GameName;ConfigRoot=$p.ConfigRoot;ConfigRoots=$p.ConfigRoots;FolderPath=$p.FolderPath}
            foreach($other in (ConfigFilesFor $ownerProfile)){
                $siblingPaths[[IO.Path]::Combine($other.folder,$other.name)]=$true
            }
        }
        if($p.Prefix -ne $request.prefix){continue}
        if($found -or $source.Hash -cne $request.profileRevision){Reject 'The profile changed. Reload ECC before editing its files.'}
        $found=@{KnownGame=$p.KnownGame;GameName=$p.GameName;ConfigRoot=$p.ConfigRoot;ConfigRoots=$p.ConfigRoots;FolderPath=$p.FolderPath}
    }
    if($pendingOwners.Values -contains $true){Reject 'Cannot verify a running profile. Resolve recovery or stop it before restoring a shared config.'}
    if(!$found){Reject 'The selected profile no longer exists. Reload ECC.'}
    $found
}
function ConfigFilesFor($profile){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    if(!$profile.ConfigRoot -and !$profile.ConfigRoots -and $profile.KnownGame -notmatch '^Project.?Zomboid$'){
        $profile.ConfigRoot=$profile.FolderPath
    }
    foreach($path in @($profile.ConfigRoot)+@($profile.ConfigRoots)){
        if($path -and [Environment]::ExpandEnvironmentVariables([string]$path) -notmatch '^(?:[a-z]:[\\/]|\\\\)'){
            Reject 'Use full local paths for profile config folders.'
        }
    }
    $roots=(Invoke-EccConfigAction Roots @{Profile=$profile}).Data.Roots
    if($profile.KnownGame -eq 'Minecraft' -and $profile.FolderPath){
        $roots=@($roots)+[Environment]::ExpandEnvironmentVariables($profile.FolderPath)
    }
    $seen=@{}
    foreach($candidate in $roots){
        $folder=LocalFolder $candidate
        if(!$folder -or $seen[$folder] -or $folder -eq $Root){continue}
        if($folder.StartsWith($Root+'\',[StringComparison]::OrdinalIgnoreCase) -and
           $folder.Substring($Root.Length+1) -match '^(Config|Desktop|Modules|Profiles|Requirements|Tools|Logs|Packaging|Docs)(\\|$)'){continue}
        $seen[$folder]=$true
        $names=(Invoke-EccConfigAction List @{Root=$folder}).Data.Files
        foreach($name in $names){
            $entry=[IO.FileInfo]::new([IO.Path]::Combine($folder,$name))
            if(!$entry.Exists -or ($entry.Attributes -band [IO.FileAttributes]::ReparsePoint)){continue}
            $id=[Ecc.ConfigFiles]::Hash($utf8.GetBytes($entry.FullName))
            @{fileId=$id;name=$name;folder=$folder}
        }
    }
    if(!$seen.Count){Reject 'No accessible local config folder. Check the profile path or start the game to generate its files.'}

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'ConfigFilesFor' $eccSpan $eccFailed}
    }
}
function NewLineLabel([string]$text,[string]$default){
    $stripped=$text.Replace("`r`n",'')
    $hasPair=$stripped.Length -ne $text.Length
    if([int]$hasPair+[int]$stripped.Contains("`n")+[int]$stripped.Contains("`r") -gt 1){return 'Mixed'}
    if($default -eq "`r`n"){return 'CRLF'}
    if($default -eq "`r"){return 'CR'}
    return 'LF'
}
function RestoreNewLines([string]$text,$source){
    $flat=$text.Replace("`r`n","`n").Replace("`r","`n")
    if((NewLineLabel $source.Text $source.NewLine) -ne 'Mixed'){return $flat.Replace("`n",$source.NewLine)}
    # Textarea input normalizes line endings. Preserve mixed separators by line.
    $endings=[regex]::Matches($source.Text,'\r\n|\r|\n')
    $lines=$flat.Split([char]10)
    $builder=[Text.StringBuilder]::new()
    for($i=0;$i -lt $lines.Length;$i++){
        if($i -gt 0){
            $ending=if($i -le $endings.Count){$endings[$i-1].Value}else{$source.NewLine}
            [void]$builder.Append($ending)
        }
        [void]$builder.Append($lines[$i])
    }
    $builder.ToString()
}
function GeneratedConfig($entry,[string]$text){
    $ext=[IO.Path]::GetExtension($entry.name)
    if($text.Length -gt 65536){Reject 'Generated view supports up to 64K characters. Use Raw for this file.'}
    if($ext -eq '.xml' -and $text -match '<!DOCTYPE'){Reject 'XML with a DTD requires an external editor.'}
    $model=(Invoke-EccConfigAction Parse @{Text=$text;Extension=$ext}).Data.Model
    if(!$model.Supported -or !$model.Editable.Count){Reject 'No supported fields. Check syntax or edit this file in Raw.'}
    $values=@{}
    foreach($change in $request.changes){
        if($change.id -isnot [string] -or $change.id -cnotmatch '^entry_\d+$' -or $values.ContainsKey($change.id) -or $change.value -isnot [string]){
            Reject 'Invalid generated edit. Reload the document.'
        }
        $values[$change.id]=$change.value
    }
    $fields=[Collections.Generic.List[object]]::new()
    $matched=0
    foreach($field in $model.Editable){
        $id=$field.EntryId
        $value=[string]$field.Value
        # Keep any trailing comment outside the input and restore it on serialization.
        if($ext -in '.ini','.cfg','.conf' -and $value -match '^("(?:\\.|[^"\\])*"|''(?:\\.|[^''\\])*''|[^"'';#]*?)([ \t]+(?:[;#].*)?)$'){
            $value=$Matches[1]
            if($values.ContainsKey($id)){$values[$id]+=$Matches[2]}
        }
        if($values.ContainsKey($id)){
            if($field.Kind -eq 'null'){Reject 'Use Raw to change a null value.'}
            $matched++
        }
        if(!$values.Count){
            $section=if($field.XmlPath){$field.XmlPath}else{$field.Section}
            $fields.Add(@{id=$id;section=$section;key=$field.Key;kind=$field.Kind;value=$value})
        }
    }
    if($matched -ne $values.Count){Reject 'Generated fields changed. Reload the document.'}
    if(!$values.Count){return @{fields=$fields.ToArray()}}
    try{$serialized=(Invoke-EccConfigAction Serialize @{Model=$model;Values=$values}).Data.Text}
    catch{Reject 'Invalid generated value. Check types, quoting and Lua literals. Draft retained.'}
    @{text=$serialized;model=$model;values=$values}
}
# The private, byte-for-byte recovery copy already made by ConfigFiles stays
# beside the game file. The portable index stores no content or absolute path.
function HistoryFolder($entry,[bool]$create){
    $folder=$Root
    $key=[Ecc.ConfigFiles]::Hash($utf8.GetBytes($entry.name.ToLowerInvariant()))
    foreach($part in 'Config','History',$key.Substring(0,24)){
        $folder=[IO.Path]::Combine($folder,$part)
        if(![IO.Directory]::Exists($folder)){
            if(!$create){return}
            [void][IO.Directory]::CreateDirectory($folder)
        }
        if(!(LocalFolder $folder)){Reject 'Config history needs an accessible local directory without links.'}
    }
    return $folder
}
function ConfigDifference([string]$before,[string]$after){
    # Report only positions. Neither original text nor even field names are
    # safe to expose across all supported formats, including modded configs.
    if([string]::Equals($before,$after,[StringComparison]::Ordinal)){return 'No text changes'}
    $left=$before.Replace("`r`n","`n").Replace("`r","`n")
    $right=$after.Replace("`r`n","`n").Replace("`r","`n")
    if([string]::Equals($left,$right,[StringComparison]::Ordinal)){return 'Line endings changed. Values hidden.'}
    if($left.Length -gt 131072 -or $right.Length -gt 131072){
        # Locate a late edit without allocating an array for every line.
        $lo=0;$hi=[Math]::Min($left.Length,$right.Length)
        while($lo -lt $hi){
            $mid=($lo+$hi+1) -shr 1
            if([string]::CompareOrdinal($left,0,$right,0,$mid) -eq 0){$lo=$mid}else{$hi=$mid-1}
        }
        $line=1+$lo-$left.Substring(0,$lo).Replace("`n",'').Length
        return "First change at line $line. Document $($before.Length) to $($after.Length) characters. Values hidden."
    }
    $a=$left.Split([char]10)
    $b=$right.Split([char]10)
    $limit=[Math]::Min($a.Length,$b.Length)
    $i=0;$tail=0
    while($i -lt $limit -and [string]::Equals($a[$i],$b[$i],[StringComparison]::Ordinal)){$i++}
    while($tail -lt ($limit-$i) -and [string]::Equals($a[$a.Length-1-$tail],$b[$b.Length-1-$tail],[StringComparison]::Ordinal)){$tail++}
    if($a.Length -eq $b.Length -and ($limit-$i-$tail) -eq 1){return "Only line $($i+1) changed. Values hidden."}
    return "Changed region starting at line $($i+1). Lines before $($a.Length-$i-$tail), after $($b.Length-$i-$tail). Values hidden."
}
function ReadHistoryItem($entry,$folder,[string]$id){
    if(!$folder -or $id -cnotmatch '^[a-f0-9]{32}\z'){Reject 'Select a valid recovery copy.'}
    $meta=[Ecc.ConfigFiles]::PathFor($folder,"$id.history")
    $backup=[Ecc.ConfigFiles]::PathFor($entry.folder,"$($entry.name).ecc-$id.bak")
    if(![IO.File]::Exists($backup) -or [IO.FileInfo]::new($backup).Length -gt 1MB -or ![IO.File]::Exists($meta) -or [IO.FileInfo]::new($meta).Length -gt 4096){Reject 'Recovery copy missing or invalid.'}
    $raw=[IO.File]::ReadAllText($meta,$utf8)
    if(!$raw.TrimStart().StartsWith('{')){Reject 'Recovery details invalid.'}
    $item=$raw|ConvertFrom-Json
    foreach($field in 'original','after','reason','actor','utc','summary'){
        if($item.$field -isnot [string]){Reject 'Recovery details invalid.'}
    }
    # Accept only summaries produced by this worker or its earlier size-only format.
    $pattern='^(?:No text changes|(?:Line endings changed|Only line [0-9]+ changed|Changed region starting at line [0-9]+\. Lines before [0-9]+, after [0-9]+|Large document \([0-9]+ to [0-9]+ (?:characters|lines)\)|First change at line [0-9]+\. Document [0-9]+ to [0-9]+ characters)\. Values hidden\.)\z'
    $date=[datetime]::MinValue
    if($item.original -cnotmatch '^[0-9A-F]{64}\z' -or $item.after -cnotmatch '^[0-9A-F]{64}\z' -or
       $item.reason -cnotin 'Raw edit','Generated edit','LAN edit','Restore' -or
       $item.actor -cnotmatch '^(?:Desktop [\p{L}\p{N}_. -]{1,64}|LAN [a-zA-Z0-9_.-]{1,48})\z' -or
       (($item.reason -ceq 'LAN edit') -ne $item.actor.StartsWith('LAN ')) -or
       ![DateTime]::TryParseExact($item.utc,'yyyy-MM-ddTHH:mm:ssZ',[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$date) -or
       $item.summary.Length -gt 160 -or $item.summary -cnotmatch $pattern){Reject 'Recovery details invalid.'}
    return @{item=$item;backup=$backup}
}
function ReviewConfig($entry,$source){
    if($request.revision -isnot [string] -or $request.revision -cne $source.Hash){Reject 'The current file changed. Reload before reviewing history.'}
    $folder=HistoryFolder $entry $false
    if($Action -eq 'History'){
        $items=[Collections.Generic.List[object]]::new()
        $skipped=0
        if($folder){
            # Several profiles can use the same filename. Only consider copies
            # belonging to this game folder, even after moving a portable ECC.
            $copies=[IO.DirectoryInfo]::new($entry.folder).EnumerateFiles($entry.name+'.ecc-*.bak')
            $records=foreach($copy in $copies){
                if($copy.Name -cnotmatch '\.ecc-([a-f0-9]{32})\.bak\z'){continue}
                $id=$Matches[1]
                $record=[IO.FileInfo]::new([IO.Path]::Combine($folder,"$id.history"))
                if($record.Exists){$record}
            }
            foreach($record in ($records|Sort-Object LastWriteTimeUtc -Descending)){
                if($items.Count -ge 100){break}
                $id=$record.BaseName
                try{
                    $item=(ReadHistoryItem $entry $folder $id).item
                    $items.Add(@{id=$id;utc=$item.utc;actor=$item.actor;reason=$item.reason;summary=$item.summary})
                }catch{$skipped++}
            }
        }
        return @{items=$items.ToArray();skipped=$skipped}
    }
    if($request.historyId -isnot [string]){Reject 'Select a valid recovery copy.'}
    $record=ReadHistoryItem $entry $folder $request.historyId
    $target=[Ecc.ConfigFiles]::Read($record.backup,$null)
    if($target.Hash -cne $record.item.original -or $target.Text.Contains([char]0)){Reject 'Recovery copy failed verification. Nothing was restored.'}
    $validation='File integrity verified. This format needs a game-specific syntax check.'
    try{
        if($entry.name -match '\.json$'){
            if([string]::IsNullOrWhiteSpace($target.Text)){throw 'Empty'}
            Add-Type -AssemblyName System.Web.Extensions
            $parser=[Web.Script.Serialization.JavaScriptSerializer]::new()
            $parser.MaxJsonLength=1048576
            $parser.RecursionLimit=256
            $null=$parser.DeserializeObject($target.Text)
            $validation='File integrity and JSON syntax verified.'
        }elseif($entry.name -match '\.xml$'){
            if($target.Text -match '<!DOCTYPE'){throw 'DTD'}
            $xml=[Xml.XmlDocument]::new()
            $xml.XmlResolver=$null
            $xml.LoadXml($target.Text)
            $validation='File integrity and XML syntax verified.'
        }
    }catch{Reject 'The recovery copy failed syntax validation. The current file has not changed.'}
    if($Action -eq 'Preview'){
        return @{target=$target.Hash;unchanged=($target.Hash -ceq $source.Hash);validation=$validation;
            summary=(ConfigDifference $source.Text $target.Text)}
    }
    if($request.target -isnot [string] -or $request.target -cne $target.Hash -or $request.confirm -isnot [bool] -or !$request.confirm -or $request.PSObject.Properties['lanActor']){
        Reject 'Review and confirm this recovery copy on the desktop first.'
    }
    return $target
}
function SaveWithHistory($entry,$source,$save){
    $folder=HistoryFolder $entry $true
    $user=[Environment]::UserName -replace '[^\p{L}\p{N}_. -]','_'
    $actor='Desktop '+$user.Substring(0,[Math]::Min(64,$user.Length))
    $reason=if($Action -eq 'Revert'){'Restore'}elseif($save.Generated){'Generated edit'}else{'Raw edit'}
    if($request.PSObject.Properties['lanActor']){
        if($request.lanActor -isnot [string] -or $request.lanActor -cnotmatch '^[a-zA-Z0-9_.-]{1,48}\z'){Reject 'Invalid browser identity.'}
        $actor='LAN '+$request.lanActor
        $reason='LAN edit'
    }
    # Check the exact bytes before replacement, including the original BOM.
    $codec=[Text.Encoding]::GetEncoding($save.CodePage,[Text.EncoderFallback]::ExceptionFallback,[Text.DecoderFallback]::ExceptionFallback)
    $bytes=$codec.GetBytes($save.Text)
    if($save.Bom){
        $preamble=$codec.GetPreamble()
        $result=[byte[]]::new($preamble.Length+$bytes.Length)
        $preamble.CopyTo($result,0)
        $bytes.CopyTo($result,$preamble.Length)
        $bytes=$result
    }
    $expected=[Ecc.ConfigFiles]::Hash($bytes)
    if($Action -eq 'Revert' -and $request.target -cne $expected){Reject 'Cannot reproduce the recovery copy in its original encoding.'}
    $item=@{actor=$actor;reason=$reason;utc=[DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ',[Globalization.CultureInfo]::InvariantCulture);
        original=$source.Hash;after=$expected;summary=(ConfigDifference $source.Text $save.Text)}
    # Reserve the index entry before permitting a write. Publish only after
    # ECC has verified the game file and its original recovery copy.
    $pending=[Ecc.ConfigFiles]::PathFor($folder,([guid]::NewGuid().ToString('N')+'.pending'))
    $stream=[IO.File]::Open($pending,'CreateNew','Write','None')
    try{
        $bytes=$utf8.GetBytes((ConvertTo-Json $item -Compress))
        $stream.Write($bytes,0,$bytes.Length)
        $stream.Flush($true)
        # Parsing or preparing a large document may have taken time.
        $null=ReadProfile
        try{$saved=(Invoke-EccConfigAction Save $save).Data}
        catch{
            if($_.Exception.Data['Ecc.ConfigSaveReceipt'].Conflict){
                Reject 'The file changed during this operation. Keep your draft and reload the file before retrying.'
            }
            throw
        }
        try{
            if($saved.Hash -cne $expected){throw 'Unexpected serialization'}
            if($saved.Backup -cnotmatch '\.ecc-([a-f0-9]{32})\.bak\z'){throw 'Invalid backup'}
            $final=[Ecc.ConfigFiles]::PathFor($folder,($Matches[1]+'.history'))
            $stream.Dispose()
            [IO.File]::Move($pending,$final)
        }catch{Reject 'The file was saved but its history entry could not be published. Keep the adjacent .bak copy and reload before continuing.'}
        return $saved
    }finally{
        $stream.Dispose()
        if([IO.File]::Exists($pending)){[IO.File]::Delete($pending)}
    }
}
function OpenConfig($entry){
    $eccSpan=[Diagnostics.Stopwatch]::StartNew()
    $eccFailed=$false
    try {

    $path=[Ecc.ConfigFiles]::PathFor($entry.folder,$entry.name)
    if([IO.FileInfo]::new($path).Length -gt 1MB){Reject 'This file exceeds the ECC editor limit of 1 MB.'}
    $source=[Ecc.ConfigFiles]::Read($path,$null)
    if($source.Text.Contains([char]0)){Reject 'This file is not a text config.'}
    if($Action -in 'History','Preview','Revert'){
        $review=ReviewConfig $entry $source
        if($Action -ne 'Revert'){return $review}
        if($review.Hash -ceq $source.Hash){Reject 'The selected version is already on disk.'}
        $save=@{Root=$entry.folder;File=$entry.name;Hash=$source.Hash;CodePage=$review.CodePage;Bom=$review.Bom;Text=$review.Text;Generated=$false}
        $saved=SaveWithHistory $entry $source $save
        if($saved.Hash -cne $review.Hash){Reject 'Restore could not be confirmed. Reload the file and review the new recovery copy.'}
        $source=$review
        $entry.backup=$saved.Backup
    }elseif($Action -in 'Save','Parse'){
        if($request.text -isnot [string] -or $request.text.Contains([char]0)){Reject 'Expected text configuration content.'}
        if($request.revision -isnot [string] -or $source.Hash -cne $request.revision){Reject 'This file changed on disk. Reload it before saving.'}
        $text=RestoreNewLines $request.text $source
        $generated=$null
        if($Action -eq 'Parse' -or $request.changes){
            $generated=GeneratedConfig $entry $text
            if($Action -eq 'Parse'){
                if($generated.ContainsKey('text')){return @{text=$generated.text}}
                return $generated
            }
            $text=$generated.text
        }
        $codec=[Text.Encoding]::GetEncoding($source.CodePage,[Text.EncoderFallback]::ExceptionFallback,[Text.DecoderFallback]::ExceptionFallback)
        try{$size=$codec.GetByteCount($text)}catch{Reject 'Some characters cannot be saved in the original encoding.'}
        if($source.Bom){$size+=$codec.GetPreamble().Length}
        if($size -gt 1MB){Reject 'The edited file would exceed the ECC editor limit of 1 MB.'}
        if($entry.name -match '\.json$' -and [string]::IsNullOrWhiteSpace($text)){Reject 'JSON content cannot be empty.'}
        if($entry.name -match '\.xml$' -and $text -match '<!DOCTYPE'){Reject 'XML with a DTD requires an external editor.'}
        if(![string]::Equals($text,$source.Text,[StringComparison]::Ordinal)){
            $save=@{Root=$entry.folder;File=$entry.name;Hash=$source.Hash;CodePage=$source.CodePage;Bom=$source.Bom;Text=$text;Generated=$false}
            if($generated){
                $save.Generated=$true
                $save.Model=$generated.model
                $save.Values=$generated.values
                $save.NewLine=$source.NewLine
            }
            try{$saved=SaveWithHistory $entry $source $save}
            catch{
                if($_.Exception -is [IO.InvalidDataException] -and $_.Exception.Message -match '^(The file was saved but|The file changed during this operation\.)'){throw}
                $receipt=$_.Exception.Data['Ecc.ConfigSaveReceipt']
                if($receipt.Verification -eq 'verified'){Reject 'Saved on disk, but rebuilding the editor failed. Reload to inspect the saved file.'}
                if($receipt.DocumentPhase -eq 'preparation'){Reject 'Invalid JSON or XML. Correct the syntax before saving.'}
                Reject 'Save could not be verified. Check for external edits or permissions and reload the file.'
            }
            $source.Text=$saved.Text
            $source.Hash=$saved.Hash
            $entry.backup=$saved.Backup
        }
    }
    $encoding=[Text.Encoding]::GetEncoding($source.CodePage).WebName.ToUpperInvariant()
    if($source.Bom){$encoding+=' BOM'}
    $entry.revision=$source.Hash
    $entry.text=$source.Text
    $entry.encoding=$encoding
    $entry.eol=NewLineLabel $source.Text $source.NewLine
    $entry

    }catch{$eccFailed=$_;throw}
    finally{
        if($script:eccWork){Complete-EccSpan 'OpenConfig' $eccSpan $eccFailed}
    }
}
function Invoke-ConfigRequest([string]$Action,[string]$payload){
try{
    $Root=LocalFolder $Root
    if(!$Root){Reject 'A local desktop installation is required.'}
    if($Action -notin 'List','Read','Parse','Save','History','Preview','Revert'){Reject 'Invalid editor action.'}
    $request=ConvertFrom-Json -InputObject $payload
    if($request.prefix -isnot [string] -or $request.prefix -notmatch '^[a-z0-9_-]{1,32}$' -or
       $request.profileRevision -isnot [string]){Reject 'Select a saved profile before opening configs.'}
    $eccSetupMs=$eccWorkerClock.Elapsed.TotalMilliseconds
    $siblingPaths=@{}
    $files=@(ConfigFilesFor (ReadProfile))
    if($Action -eq 'List'){$reply=@{ok=$true;files=$files}}
    else{
        $selected=@($files | Where-Object {$_.fileId -ceq $request.fileId})
        if($selected.Count -ne 1){Reject 'File unavailable. Refresh the config list.'}
        if($Action -eq 'Revert' -and $siblingPaths.ContainsKey([IO.Path]::Combine($selected[0].folder,$selected[0].name))){
            Reject 'Another running or recovering server shares this file. Stop that server and finish recovery before restoring this config.'
        }
        $reply=@{ok=$true;document=(OpenConfig $selected[0])}
    }
}catch{
    $message=if($_.Exception -is [IO.InvalidDataException]){$_.Exception.Message}else{"Config $Action failed. Check the local folder and file permissions."}
    # Keep Windows access denial distinct from document validation. Exception
    # text can contain the private path, so send only the fixed category.
    $access=if($_.Exception.GetBaseException() -is [UnauthorizedAccessException]){'denied'}
    $reply=@{ok=$false;error=$message;access=$access}
}
$reply.work=$script:eccWork
$reply.workerMs=$eccWorkerClock.Elapsed.TotalMilliseconds
$reply.setupMs=$eccSetupMs
[Console]::WriteLine((ConvertTo-Json -InputObject $reply -Depth 6 -Compress))
}

# Only module code stays warm. File lists, revisions and documents are local
# to Invoke-ConfigRequest and the profile is checked even on a repeated read.
try{
    $compiled=Join-Path $PSScriptRoot 'Host\bin\Portable\Ecc.ProfileTypes.dll'
    if([IO.File]::Exists($compiled)){[void][Reflection.Assembly]::LoadFrom($compiled)}
    Import-Module (Join-Path (Split-Path $PSScriptRoot) 'Modules\ConfigDocuments.psm1') -DisableNameChecking
}catch{
    [Console]::WriteLine('{"ok":false,"error":"Configuration tools could not load. Check the ECC installation."}')
    return
}
if($Action -ne 'Session'){
    Invoke-ConfigRequest $Action ([Console]::In.ReadToEnd())
    return
}
$setup=$eccWorkerClock.Elapsed.TotalMilliseconds
[Console]::WriteLine((ConvertTo-Json -InputObject @{ok=$true;work=$script:eccWork;workerMs=$setup;setupMs=$setup} -Depth 6 -Compress))
while($null -ne ($line=[Console]::In.ReadLine())){
    $script:eccWork.Clear()
    $eccWorkerClock.Restart()
    $fields=$line.Split([char]9,2)
    if($fields.Count -ne 2){break}
    Invoke-ConfigRequest $fields[0] $fields[1]
    $fields=$line=$null
    $Error.Clear()
}
