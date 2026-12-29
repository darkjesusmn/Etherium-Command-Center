using System.Text.Json;
using Microsoft.Win32.SafeHandles;

namespace Ecc.Desktop;

internal sealed partial class StorageInventory
{
    // Only the host's validated ProfileBridge Refresh result may supply paths.
    // Never retain command lines, names, or a previous profile selection.
    internal sealed record Location(string Folder,string Launcher);
    internal sealed record Locations(List<Location> Items,int Invalid);
    internal Func<CancellationToken,Task<Locations>>? ReadLocations { get; set; }
    internal sealed record GameDrive(string drive,long usedBytes,long freeBytes,long availableBytes,
        long totalBytes,long logicalBytes,long files);
    internal sealed record GameReport(int folders,int shared,int included,long skipped,long logicalBytes,long files,
        long worldBytes,long modBytes,GameDrive[] drives,bool available=true)
    {
        internal static readonly GameReport Unavailable=new(0,0,0,0,0,0,0,0,[],false);
    }

    internal static Locations ProjectLocations(JsonElement reply)
    {
        var items=new List<Location>();
        int invalid=reply.GetProperty("issues").GetArrayLength();
        foreach(var row in reply.GetProperty("profiles").EnumerateArray()){
            if(row.TryGetProperty("directory",out var directory)&&directory.ValueKind==JsonValueKind.String&&
               row.TryGetProperty("executable",out var file)&&file.ValueKind==JsonValueKind.String)
                items.Add(new(directory.GetString()!,file.GetString()!));
            else invalid++;
        }
        return new(items,invalid);
    }

    // Hold parents from the drive down until the walk finishes. Never let a
    // junction, a network drive or a path above ECC expand the review scope.
    private static void HoldParents(DirectoryInfo directory,Stack<SafeFileHandle> pins)
    {
        var parents=new Stack<DirectoryInfo>();
        for(var parent=directory.Parent;parent!=null;parent=parent.Parent)parents.Push(parent);
        while(parents.TryPop(out var parent))pins.Push(Pin(parent.FullName));
    }
    private static bool ContainsFolder(string parent,string path)=>
        path.Equals(parent,StringComparison.OrdinalIgnoreCase)||
        path.StartsWith(parent+Path.DirectorySeparatorChar,StringComparison.OrdinalIgnoreCase);

    private static bool PlainPath(string path)=>path.Length>0&&path.Length<=32767&&
        !path.Any(c=>char.IsControl(c)||c is ':' or '*' or '?' or '"' or '<' or '>' or '|')&&
        !path.Split('\\','/').Any(p=>p.EndsWith('.')||p.EndsWith(' '));

    private static string ServerFolder(string path)
    {
        if(path.Length<4||!char.IsAsciiLetter(path[0])||path[1]!=':'||path[2] is not ('\\' or '/')||
           !PlainPath(path[3..]))throw new InvalidDataException();
        var full=Path.TrimEndingDirectorySeparator(Path.GetFullPath(path));
        if(full.Length<=3||new DriveInfo(full[..3]).DriveType!=DriveType.Fixed)throw new InvalidDataException();
        return full;
    }

    private static void CheckLauncher(string folder,string launcher,Stack<SafeFileHandle> pins)
    {
        // A stale folder can have a new owner after a drive move. Require the
        // saved launch file inside it, without reading or running the file.
        if(Path.IsPathFullyQualified(launcher)){
            if(!char.IsAsciiLetter(launcher[0])||launcher[1]!=':'||!PlainPath(launcher[3..]))
                throw new InvalidDataException();
            launcher=Path.GetFullPath(launcher);
            if(!ContainsFolder(folder,launcher)||launcher.Length<=folder.Length)throw new InvalidDataException();
            launcher=launcher[(folder.Length+1)..];
        }
        if(!PlainPath(launcher)||Path.IsPathRooted(launcher)||
            Path.GetExtension(launcher).ToLowerInvariant() is not (".bat" or ".cmd" or ".exe" or ".jar" or ".ps1" or ".dll"))
            throw new InvalidDataException();
        var file=new FileInfo(Path.Combine(folder,launcher));
        var dirs=new Stack<string>();
        for(var d=file.Directory;d!=null&&!d.FullName.Equals(folder,StringComparison.OrdinalIgnoreCase);d=d.Parent)
            dirs.Push(d.FullName);
        while(dirs.TryPop(out var path))pins.Push(Pin(path));
        if((File.GetAttributes(file.FullName)&(FileAttributes.Directory|FileAttributes.ReparsePoint|FileAttributes.Offline))!=0)
            throw new InvalidDataException();
    }

    private static GameReport MeasureGames(string root,Locations source,CancellationToken token)
    {
        string ecc=Path.TrimEndingDirectorySeparator(Path.GetFullPath(root));
        var candidates=new List<Location>();
        var measured=new List<string>();
        var drives=new Dictionary<string,GameDrive>(StringComparer.OrdinalIgnoreCase);
        long skipped=source.Invalid,bytes=0,files=0,worlds=0,mods=0;
        int shared=0,included=0;
        var options=new EnumerationOptions{AttributesToSkip=0,IgnoreInaccessible=false,RecurseSubdirectories=false};
        bool Unavailable(Exception e)=>e is IOException or UnauthorizedAccessException or ArgumentException or InvalidDataException or NotSupportedException;

        void Visit(DirectoryInfo dir,int depth,bool world=false,bool mod=false)
        {
            token.ThrowIfCancellationRequested();
            if(depth>128){skipped++;return;}
            using var pin=Pin(dir.FullName);
            foreach(var item in dir.EnumerateFileSystemInfos("*",options)){
                token.ThrowIfCancellationRequested();
                try{
                    if((item.Attributes&(FileAttributes.Offline|FileAttributes.ReparsePoint))!=0){skipped++;continue;}
                    if(item is DirectoryInfo child){
                        var kind=world||mod?null:StoragePolicy.GameFolder(child.Name,dir.Name);
                        Visit(child,depth+1,world||kind=="worlds",mod||kind is "mods" or "backups");
                    }else{
                        long size=((FileInfo)item).Length;
                        bytes=checked(bytes+size);
                        files++;
                        // Subtotals overlap neither each other nor the ECC budget.
                        if(world)worlds+=size;
                        else if(mod)mods+=size;
                    }
                }catch(Exception ex) when(Unavailable(ex)){skipped++;}
            }
        }

        foreach(var item in source.Items){
            token.ThrowIfCancellationRequested();
            try{
                var path=ServerFolder(item.Folder);
                if(ContainsFolder(path,ecc)){skipped++;continue;}
                candidates.Add(new(path,item.Launcher));
            }catch(Exception ex) when(Unavailable(ex)){skipped++;}
        }

        // Parents first. Two profiles can intentionally share the same folder
        // or point at a separate headless install beneath the server directory.
        foreach(var item in candidates.OrderBy(x=>x.Folder.Length)){
            token.ThrowIfCancellationRequested();
            var pins=new Stack<SafeFileHandle>();
            try{
                var folder=new DirectoryInfo(item.Folder);
                HoldParents(folder,pins);
                pins.Push(Pin(folder.FullName));
                CheckLauncher(item.Folder,item.Launcher,pins);
                // Only deduplicate bytes. Every saved profile needs a valid launcher,
                // including references nested inside a previously measured folder.
                if(ContainsFolder(ecc,item.Folder)){included++;continue;}
                if(measured.Any(parent=>ContainsFolder(parent,item.Folder))){shared++;continue;}
                var volume=new DriveInfo(folder.Root.FullName);
                var key=volume.Name[..2].ToUpperInvariant();
                if(!drives.TryGetValue(key,out var info)){
                    var total=volume.TotalSize;
                    var free=volume.TotalFreeSpace;
                    info=new(key,total-free,free,volume.AvailableFreeSpace,total,0,0);
                }
                var before=bytes;
                var count=files;
                measured.Add(item.Folder);
                try{Visit(folder,0);}
                finally{
                    drives[key]=info with {logicalBytes=info.logicalBytes+(bytes-before),files=info.files+(files-count)};
                }
            }catch(Exception ex) when(Unavailable(ex)){skipped++;}
            finally{while(pins.TryPop(out var pin))pin.Dispose();}
        }
        return new(measured.Count,shared,included,skipped,bytes,files,worlds,mods,drives.Values.ToArray());
    }
}
