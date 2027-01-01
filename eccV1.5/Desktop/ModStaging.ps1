# Dot-source after LocalGuards.ps1. The worker owns the ECC root, operation ID,
# trusted local source selection and callbacks. No game directory is opened here.
if(!('Ecc.ModStageIO' -as [type])){
    Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
namespace Ecc {
    public sealed class ModStageIO {
        [StructLayout(LayoutKind.Sequential)] struct FileInformation {
            public uint Attributes;
            public System.Runtime.InteropServices.ComTypes.FILETIME Created,Accessed,Written;
            public uint Volume,SizeHigh,SizeLow,Links,IndexHigh,IndexLow;
        }
        [DllImport("kernel32.dll",SetLastError=true)]
        static extern bool GetFileInformationByHandle(SafeFileHandle handle,out FileInformation info);
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        static extern bool CreateDirectory(string path,IntPtr security);
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        static extern bool MoveFileEx(string from,string to,uint flags);
        public static void MoveOriginal(string from,string to) {
            // No MOVEFILE_COPY_ALLOWED or MOVEFILE_REPLACE_EXISTING. The
            // operating system refuses cross-volume moves and collisions.
            if(!MoveFileEx(from,to,0))throw new IOException("Move the mod manually or put ECC on the same drive.");
        }
        public static void Reserve(string path) {
            if(!CreateDirectory(path,IntPtr.Zero))throw new InvalidDataException("Cannot reserve a new mod staging folder. Check permissions and free space.");
        }
        public static void EnsureRegular(FileStream file) {
            FileInformation info;
            if(!GetFileInformationByHandle(file.SafeFileHandle,out info) || info.Links!=1 ||
               (info.Attributes & (uint)(FileAttributes.ReparsePoint|FileAttributes.Device|FileAttributes.Directory))!=0)
                throw new InvalidDataException("Select a regular mod file without links.");
        }

        // Delete the verified file by its exclusive handle. A second path
        // lookup could otherwise remove an unrelated replacement.
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
        static extern SafeFileHandle CreateFile(string path,uint access,uint share,IntPtr security,uint mode,uint flags,IntPtr template);
        [DllImport("kernel32.dll", SetLastError=true)]
        static extern bool SetFileInformationByHandle(SafeFileHandle handle,int kind,ref byte delete,uint size);
        public static void DeleteVerified(string path,string expected) {
            using(var handle=CreateFile(path,0x80010000,0,IntPtr.Zero,3,0x00200000,IntPtr.Zero)) {
                if(handle.IsInvalid)throw new IOException("Cannot open the selected mod for removal.");
                using(var file=new FileStream(handle,FileAccess.Read))
                using(var hash=System.Security.Cryptography.SHA256.Create()) {
                    EnsureRegular(file);
                    if(!String.Equals(BitConverter.ToString(hash.ComputeHash(file)).Replace("-",""),expected,StringComparison.OrdinalIgnoreCase))
                        throw new InvalidDataException("Mod changed during removal.");
                    byte remove=1;
                    if(!SetFileInformationByHandle(handle,4,ref remove,1))throw new IOException("The selected mod could not be removed.");
                }
            }
        }

        // .NET Framework's ZipArchive materializes the directory and does not
        // validate content CRCs. Bound metadata first and retain CRCs in order.
        public static uint[] DirectoryCrcs(Stream file) {
            return ReadDirectory(file,10000,4194304);
        }
        // A loader JAR may contain many class files. These limits never
        // increase the number of files ECC can extract from an install ZIP.
        public static uint[] JarDirectoryCrcs(Stream file) {
            return ReadDirectory(file,50000,16777216);
        }
        static uint[] ReadDirectory(Stream file,int limit,int directoryLimit) {
            var bad=new InvalidDataException("Invalid or unsupported mod ZIP. Choose a standard single-volume ZIP without encryption.");
            int tailSize=(int)Math.Min(file.Length,65535+22);
            file.Position=file.Length-tailSize;
            using(var reader=new BinaryReader(file,System.Text.Encoding.UTF8,true)) {
                byte[] tail=reader.ReadBytes(tailSize);
                int pos=tail.Length-22;
                while(pos>=0 && BitConverter.ToUInt32(tail,pos)!=0x06054b50)pos--;
                if(pos<0 || pos+22+BitConverter.ToUInt16(tail,pos+20)!=tail.Length ||
                   BitConverter.ToUInt32(tail,pos+4)!=0)throw bad;
                int count=BitConverter.ToUInt16(tail,pos+10);
                long size=BitConverter.ToUInt32(tail,pos+12),start=BitConverter.ToUInt32(tail,pos+16);
                if(count<1 || count>limit || count!=BitConverter.ToUInt16(tail,pos+8) ||
                   size>directoryLimit || start+size!=file.Length-tailSize+pos)throw bad;
                file.Position=start;
                var crc=new uint[count];
                for(int i=0;i<count;i++) {
                    if(reader.ReadUInt32()!=0x02014b50)throw bad;
                    file.Position+=4;
                    int flags=reader.ReadUInt16(),method=reader.ReadUInt16();
                    if((flags & ~0x080e)!=0 || (method!=0 && method!=8))throw bad;
                    file.Position+=4;
                    crc[i]=reader.ReadUInt32();
                    file.Position+=8;
                    int name=reader.ReadUInt16(),extra=reader.ReadUInt16(),comment=reader.ReadUInt16();
                    if(name==0 || name>1024 || reader.ReadUInt16()!=0)throw bad;
                    file.Position+=6;
                    if(reader.ReadUInt32()>=start)throw bad;
                    file.Position+=name+extra+comment;
                    if(file.Position>start+size)throw bad;
                }
                if(file.Position!=start+size)throw bad;
                file.Position=0;
                return crc;
            }
        }
        public static string ReadDescriptor(Stream source,long length,uint crc) {
            var bad=new InvalidDataException("Invalid mod descriptor size or checksum.");
            if(length<1 || length>1048576)throw bad;
            byte[] data=new byte[(int)length];
            int pos=0;
            while(pos<data.Length) {
                int read=source.Read(data,pos,data.Length-pos);
                if(read==0)throw bad;
                pos+=read;
            }
            if(source.ReadByte()!=-1)throw bad;
            var check=new ModStageIO();
            check.Append(data,pos);
            if(check.Crc!=crc)throw bad;
            return new System.Text.UTF8Encoding(false,true).GetString(data).TrimStart('\uFEFF');
        }
        static readonly uint[] table=new uint[256];
        static ModStageIO() {
            for(uint i=0;i<256;i++) {
                uint x=i;
                for(int j=0;j<8;j++)x=(x>>1)^((x&1)==0?0:0xedb88320u);
                table[i]=x;
            }
        }
        uint state=0xffffffff;
        public void Append(byte[] data,int count) {
            for(int i=0;i<count;i++)state=table[(state^data[i])&255]^(state>>8);
        }
        public uint Crc {get{return ~state;}}
    }
}
'@
}

function Resolve-EccModRelativePath([string]$RelativePath){
    $path=$RelativePath.Replace('/','\')
    $parts=$path.Split('\')
    if(!$path -or $path.Length -gt 240 -or $parts.Length -gt 32){Refuse 'The mod path is empty or too long.'}
    foreach($part in $parts){
        if(!$part -or $part -match '[%~:*?"<>|\x00-\x1f\ufffd]|[. ]\z|\A(CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|COM[0-9\u00b9\u00b2\u00b3]|LPT[0-9\u00b9\u00b2\u00b3]) *(\.|\z)' -or
            $part -match '\.(lnk|url|scf|website|library-ms|search-ms)\z'){
            Refuse 'The mod contains an unsafe or linked path.'
        }
    }
    return $path
}

function Test-EccModConfig([string]$RelativePath){
    $path=$RelativePath.Replace('/','\')
    if($path -match '(^|\\)(configs?|configuration|settings|defaultconfigs)(\\|$)'){return $true}
    if($path -match '(^|\\)(package|manifest|fabric\.mod|quilt\.mod)\.json$|(^|\\)(neoforge\.)?mods\.toml$'){return $false}
    return $path -match '\.(cfg|config|conf|ini|toml|json[5c]?|ya?ml|properties|xml|env|prefs|settings)$|(^|\\)(config|settings|options)(\.|$)'
}

function Resolve-EccModStageRoot([string]$EccRoot,[string]$StageRoot){
    $base=(LocalPath $EccRoot).TrimEnd('\')
    $id=[IO.Path]::GetFileName($StageRoot)
    if($base.Length -le 3 -or ![IO.Directory]::Exists($base) -or $id -cnotmatch '\A[0-9a-f]{32}\z' -or
       ![string]::Equals($StageRoot,"$base\Requirements\GameWork\ModStaging\$id",[StringComparison]::OrdinalIgnoreCase)){
        Refuse 'Invalid ECC mod staging folder.'
    }
    return LocalPath $StageRoot
}

function Remove-EccModStage([string]$EccRoot,[string]$StageRoot){
    $stage=Resolve-EccModStageRoot $EccRoot $StageRoot
    if(![IO.Directory]::Exists($stage)){return}
    # Inspect each level before entering it. A substituted junction must never
    # turn an interrupted copy into a recursive removal outside this stage.
    $pending=[Collections.Generic.Stack[string]]::new()
    $folders=[Collections.Generic.Stack[string]]::new()
    $pending.Push($stage)
    while($pending.Count){
        $folder=LocalPath $pending.Pop()
        $folders.Push($folder)
        foreach($item in [IO.DirectoryInfo]::new($folder).EnumerateFileSystemInfos()){
            if($item.Attributes -band [IO.FileAttributes]::ReparsePoint){Refuse 'Staging cleanup stopped at a linked item.'}
            if($item -is [IO.DirectoryInfo]){$pending.Push($item.FullName)}
            else{[IO.File]::Delete($item.FullName)}
        }
    }
    while($folders.Count){[IO.Directory]::Delete($folders.Pop(),$false)}
}

function Invoke-EccModStage {
    param(
        [string]$EccRoot,[string]$StageRoot,[string]$Source,
        [ValidateSet('File','Zip')][string]$Kind='File',[string]$RelativePath,
        [string]$Sha256,[long]$ExpectedBytes=-1,[scriptblock]$Progress,[scriptblock]$Cancelled,
        [long]$AvailableBytes=[long]::MaxValue
    )
    $stageClock=[Diagnostics.Stopwatch]::StartNew()
    $failed=$true
    $reserved=$false
    $archive=$stream=$null
    try{
        $stage=Resolve-EccModStageRoot $EccRoot $StageRoot
        $path=LocalPath $Source
        if(![IO.File]::Exists($path)){Refuse 'The local mod package is missing or inaccessible.'}
        if($Sha256 -and $Sha256 -notmatch '\A[0-9a-f]{64}\z'){Refuse 'Invalid mod SHA-256 checksum.'}
        if($Cancelled -and (& $Cancelled)){throw [OperationCanceledException]::new('Mod staging cancelled.')}
        $stream=[IO.File]::Open($path,'Open','Read','Read')
        [Ecc.ModStageIO]::EnsureRegular($stream)
        $bytes=$stream.Length
        if($bytes -le 0 -or $bytes -gt 1GB){Refuse 'Choose a nonempty mod package no larger than 1 GiB.'}
        if($ExpectedBytes -ne -1 -and $bytes -ne $ExpectedBytes){Refuse 'Mod package size mismatch. Download the complete file again.'}
        $buffer=[byte[]]::new(131072)
        $plan=[Collections.Generic.List[object]]::new()
        $total=0L
        if($Kind -eq 'Zip'){
            if($RelativePath){Refuse 'ZIP staging uses the validated entry paths.'}
            Add-Type -AssemblyName System.IO.Compression
            $hash=[Security.Cryptography.SHA256]::Create()
            try{
                while(($n=$stream.Read($buffer,0,$buffer.Length)) -gt 0){
                    if($Cancelled -and (& $Cancelled)){throw [OperationCanceledException]::new('Mod staging cancelled.')}
                    $null=$hash.TransformBlock($buffer,0,$n,$null,0)
                }
                $null=$hash.TransformFinalBlock($buffer,0,0)
                $sourceHash=[BitConverter]::ToString($hash.Hash).Replace('-','')
            }finally{$hash.Dispose()}
            if($Sha256 -and $sourceHash -ne $Sha256){Refuse 'Mod package SHA-256 checksum mismatch.'}
            $crcs=[Ecc.ModStageIO]::DirectoryCrcs($stream)
            $archive=[IO.Compression.ZipArchive]::new($stream,'Read',$true)
            if($archive.Entries.Count -ne $crcs.Length){Refuse 'Inconsistent mod ZIP entry count.'}
            $seen=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            $dirs=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            $files=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            $index=-1
            foreach($entry in $archive.Entries){
                $index++
                if($Cancelled -and (& $Cancelled)){throw [OperationCanceledException]::new('Mod staging cancelled.')}
                $name=$entry.FullName.Replace('/','\')
                $dir=$name.EndsWith('\')
                $mode=($entry.ExternalAttributes -shr 16) -band 0xf000
                if(($entry.ExternalAttributes -band 0x448) -or $mode -notin 0,0x4000,0x8000 -or
                   ($dir -and ($entry.Length -ne 0 -or $mode -eq 0x8000)) -or
                   (!$dir -and ($mode -eq 0x4000 -or ($entry.ExternalAttributes -band 16)))){
                    Refuse 'Unsupported link, device or folder in mod ZIP.'
                }
                if($dir){$name=$name.Substring(0,$name.Length-1)}
                $relative=Resolve-EccModRelativePath $name
                if(!$seen.Add($relative) -or (!$dir -and $dirs.Contains($relative))){Refuse 'Duplicate or conflicting mod paths.'}
                $parent=[IO.Path]::GetDirectoryName($relative)
                while($parent){
                    if($files.Contains($parent)){Refuse 'A mod file conflicts with a folder.'}
                    $null=$dirs.Add($parent)
                    $parent=[IO.Path]::GetDirectoryName($parent)
                }
                if($dir){$null=$dirs.Add($relative);continue}
                $null=$files.Add($relative)
                if($entry.Length -lt 0 -or $entry.Length -gt (1GB-$total)){Refuse 'Expanded mod exceeds 1 GiB.'}
                $total+=$entry.Length
                $plan.Add(@{Relative=$relative;Entry=$entry;Bytes=$entry.Length;Crc=$crcs[$index]})
            }
            if(!$plan.Count -or !$total){Refuse 'The mod ZIP has no usable files.'}
        }else{
            if(!$RelativePath){$RelativePath=[IO.Path]::GetFileName($path)}
            $total=$bytes
            $plan.Add(@{Relative=(Resolve-EccModRelativePath $RelativePath);Bytes=$bytes})
        }
        $free=[Math]::Min($AvailableBytes,[IO.DriveInfo]::new($stage.Substring(0,1)).AvailableFreeSpace)
        if($free -lt ($total+4096L*$plan.Count)){Refuse 'Insufficient free space for mod staging.'}
        $null=[IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($stage))
        $null=LocalPath $stage
        [Ecc.ModStageIO]::Reserve($stage)
        $reserved=$true
        $manifest=[Collections.Generic.List[object]]::new()
        $copied=0L
        if($Progress){$null=& $Progress $copied $total}
        foreach($item in $plan){
            if($Cancelled -and (& $Cancelled)){throw [OperationCanceledException]::new('Mod staging cancelled.')}
            $target=LocalPath "$stage\$($item.Relative)"
            if(!$target.StartsWith("$stage\",[StringComparison]::OrdinalIgnoreCase)){Refuse 'Mod file escaped its staging folder.'}
            $null=[IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($target))
            $null=LocalPath $target
            $reader=$writer=$null
            $hash=[Security.Cryptography.SHA256]::Create()
            try{
                if($archive){$reader=$item.Entry.Open();$crc=[Ecc.ModStageIO]::new()}else{$reader=$stream}
                $writer=[IO.File]::Open($target,'CreateNew','Write','None')
                $left=$item.Bytes
                while(($n=$reader.Read($buffer,0,$buffer.Length)) -gt 0){
                    if($Cancelled -and (& $Cancelled)){throw [OperationCanceledException]::new('Mod staging cancelled.')}
                    $left-=$n
                    if($left -lt 0){Refuse 'Expanded mod file exceeds its declared size.'}
                    if($archive){$crc.Append($buffer,$n)}
                    $null=$hash.TransformBlock($buffer,0,$n,$null,0)
                    $writer.Write($buffer,0,$n)
                    $copied+=$n
                    if($Progress){$null=& $Progress $copied $total}
                }
                if($left -ne 0 -or ($archive -and $crc.Crc -ne $item.Crc)){Refuse 'Incomplete or corrupt mod file. Download the complete file again.'}
                $null=$hash.TransformFinalBlock($buffer,0,0)
                $digest=[BitConverter]::ToString($hash.Hash).Replace('-','')
                if(!$archive){
                    $sourceHash=$digest
                    if($Sha256 -and $digest -ne $Sha256){Refuse 'Mod package SHA-256 checksum mismatch.'}
                }
            }finally{
                $hash.Dispose()
                if($writer){$writer.Dispose()}
                if($archive -and $reader){$reader.Dispose()}
            }
            $manifest.Add([pscustomobject]@{RelativePath=$item.Relative;Sha256=$digest;Bytes=$item.Bytes;IsConfig=(Test-EccModConfig $item.Relative)})
        }
        if($Cancelled -and (& $Cancelled)){throw [OperationCanceledException]::new('Mod staging cancelled.')}
        $failed=$false
        return [pscustomobject]@{StageRoot=$stage;Sha256=$sourceHash;Bytes=$bytes;ExpandedBytes=$total;Files=$manifest.ToArray()}
    }catch [OperationCanceledException]{$failed=$_;throw}
    catch [IO.InvalidDataException]{
        $failed=$_
        $cause=$_.Exception.GetBaseException()
        if($cause.TargetSite.DeclaringType.Namespace -like 'System.IO.Compression*'){
            Refuse 'Incomplete or corrupt mod ZIP. Download the complete file again.'
        }
        throw $cause
    }
    catch [UnauthorizedAccessException]{$failed=$_;Refuse 'Permission denied while staging the mod. Check read and write access.'}
    catch{$failed=$_;Refuse 'Could not stage the mod. Check the local package, permissions and free space.'}
    finally{
        try{
            if($archive){$archive.Dispose()}
            if($stream){$stream.Dispose()}
            if($failed -and $reserved){Remove-EccModStage $EccRoot $stage}
        }finally{
            if($script:eccWork){Complete-EccSpan 'Invoke-EccModStage' $stageClock $failed}
        }
    }
}
