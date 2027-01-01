using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Win32.SafeHandles;

namespace Ecc.Desktop;

internal sealed partial class StorageInventory
{
    private static readonly string[] OwnedFolders = ["Config","Profiles","Logs","Backups","Exports",
        "Desktop","Requirements","Modules","Tools","Notices","Packaging","Artwork","Layouts"];

    // Do this before creating Temp, the session lease, browser data or log files.
    // A profile can refer to a missing installation. Never probe a remote game path.
    internal static void CheckOwnership(string root,string? captureFolder=null,bool checkExports=true)
    {
        DiagnosticExports.Check(root);
        // Profiles are compared as full Windows paths. Normalize a caller's
        // alternate separators and trailing slash before building the anchors.
        root=Path.TrimEndingDirectorySeparator(Path.GetFullPath(root));
        using var rootPin=Pin(root);
        DiagnosticExports.VerifyFinalPath(rootPin,root);
        var anchors=OwnedFolders.Select(name=>Path.Combine(root,name)).ToList();
        if(captureFolder!=null)anchors.Add(captureFolder);
        // History review and direct removal never access Exports. Keep it in
        // the overlap checks even if this operation needs no export storage.
        foreach(var path in anchors)
            if(checkExports||path!=Path.Combine(root,"Exports"))DiagnosticExports.Check(path);
        var profiles=Path.Combine(root,"Profiles");
        try{File.GetAttributes(profiles);}
        catch(DirectoryNotFoundException){return;}
        catch(FileNotFoundException){return;}
        using var pin=Pin(profiles);
        var checkedLocations=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach(var file in Directory.EnumerateFiles(profiles,"*.json")){
            DiagnosticExports.Check(file);
            using var stream=File.OpenRead(file);
            DiagnosticExports.Verify(stream.SafeFileHandle,file);
            if(stream.Length>8*1024*1024)throw new InvalidDataException("Cannot verify an oversized profile.");
            using var reader=new StreamReader(stream,new UTF8Encoding(false,true));
            using var profile=JsonDocument.Parse(reader.ReadToEnd(),new JsonDocumentOptions{AllowDuplicateProperties=false});
            var fields=profile.RootElement.EnumerateObject().ToDictionary(p=>p.Name,p=>p.Value,StringComparer.OrdinalIgnoreCase);
            if(!fields.TryGetValue("FolderPath",out var folder)||string.IsNullOrWhiteSpace(folder.GetString()))
                throw new InvalidDataException("Cannot verify game storage. Check the saved profile folder.");
            string home=CheckLocation(folder.GetString()!,null,false);
            foreach(var key in new[]{"WorkingDirectory","Executable","BackupDir","ConfigRoot","ConfigRoots",
                "ServerLogRoot","ServerLogPath","ServerLogFile","FikaLogPath","SavePath","WorldPath","SaveDirectory","WorldDirectory"}){
                if(!fields.TryGetValue(key,out var value)||value.ValueKind==JsonValueKind.Null)continue;
                if(key=="ConfigRoots"&&value.ValueKind==JsonValueKind.Array){
                    foreach(var item in value.EnumerateArray())CheckLocation(item.GetString(),home,false);
                }else CheckLocation(value.GetString(),home,key is "Executable" or "ServerLogPath" or "ServerLogFile" or "FikaLogPath");
            }
        }

        string CheckLocation(string? value,string? home,bool file)
        {
            if(string.IsNullOrWhiteSpace(value))return "";
            string path=Environment.ExpandEnvironmentVariables(value);
            if(home!=null&&!Path.IsPathRooted(path))path=Path.Combine(home,path);
            if(!Path.IsPathFullyQualified(path)||path.StartsWith(@"\\")||!char.IsAsciiLetter(path[0])||
                path[1]!=':'||path.AsSpan(2).Contains(':')||path.Contains('%')||
                path.Split('\\','/').Any(part=>part is not ("." or "..")&&(part.EndsWith(' ')||part.EndsWith('.'))))
                throw new InvalidDataException("Cannot verify a game path. Use a fully qualified local server folder.");
            path=Path.TrimEndingDirectorySeparator(Path.GetFullPath(path));
            if(file)path=Path.GetDirectoryName(path)??throw new InvalidDataException();
            if(path.Length<=3||ContainsFolder(path,root)||anchors.Any(anchor=>ContainsFolder(anchor,path)||ContainsFolder(path,anchor)))
                throw new IOException("Game storage overlaps ECC storage. Separate the game and ECC folders before continuing.");
            if(checkedLocations.Add(path))CheckLocationParents(path);
            return path;
        }
    }

    // Resolve existing ancestors in order. Never follow a junction to discover
    // where a game is, or let an alternate name conceal a storage overlap.
    private static void CheckLocationParents(string path)
    {
        if(new DriveInfo(path[..3]).DriveType!=DriveType.Fixed)
            throw new IOException("Cannot verify a game folder on this drive.");
        var held=new Stack<SafeFileHandle>();
        try{
            string current=path[..3];
            foreach(var part in path[3..].Split(Path.DirectorySeparatorChar,StringSplitOptions.RemoveEmptyEntries)){
                current=Path.Combine(current,part);
                try{File.GetAttributes(current);}
                catch(FileNotFoundException){break;}
                catch(DirectoryNotFoundException){break;}
                var handle=Pin(current);
                held.Push(handle);
                DiagnosticExports.VerifyFinalPath(handle,current);
            }
        }finally{while(held.TryPop(out var handle))handle.Dispose();}
    }

    internal static string CapturePath(string root,string requested)
    {
        var path=Path.GetFullPath(requested,root);
        var folder=Path.GetDirectoryName(path)??throw new InvalidDataException();
        if(!new[]{"Docs","Exports",Path.Combine("Desktop","Host","obj")}.Any(name=>ContainsFolder(Path.Combine(root,name),folder))||
            !Regex.IsMatch(Path.GetFileName(path),@"\A[A-Za-z0-9_-][A-Za-z0-9_.-]*\.png\z",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant))
            throw new IOException("Smoke images require a local PNG path under ECC Docs, Exports or Desktop/Host/obj.");
        CheckOwnership(root,folder);
        DiagnosticExports.Check(path);
        return path;
    }

    internal static FileStream OpenCapture(string root,string path)
    {
        // A smoke run may spend minutes rendering before opening each image.
        // Re-read claims for the actual destination, including generated siblings.
        path=CapturePath(root,path);
        var output=new FileStream(path,FileMode.OpenOrCreate,FileAccess.Write,FileShare.None);
        try{
            DiagnosticExports.Verify(output.SafeFileHandle,path);
            output.SetLength(0);
            return output;
        }catch{output.Dispose();throw;}
    }

    internal static string ExportFolder(string root)
    {
        CheckOwnership(root);
        var folder=Path.Combine(root,"Exports");
        Directory.CreateDirectory(folder);
        DiagnosticExports.Check(folder);
        return folder;
    }

    internal static void PublishExport(string root,string path,string suffix,byte[] bytes,CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        var folder=Path.Combine(root,"Exports");
        var name=Path.GetFileName(path);
        if(!string.Equals(Path.GetDirectoryName(path),folder,StringComparison.OrdinalIgnoreCase)||
           !name.EndsWith(suffix,StringComparison.OrdinalIgnoreCase)||name.IndexOfAny(Path.GetInvalidFileNameChars())>=0||
           Regex.IsMatch(name,@"\A(?:CON|PRN|AUX|NUL|COM[0-9]|LPT[0-9]) *\.",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant))
            throw new InvalidDataException("Select a new file directly in ECC Exports.");
        var pins=new Stack<SafeFileHandle>();
        try{
            HoldParents(new DirectoryInfo(folder),pins);
            pins.Push(Pin(ExportFolder(root)));
            var final=Path.Combine(folder,name);
            DiagnosticExports.Check(final);
            var temp=Path.Combine(folder,".ecc-export-"+Guid.NewGuid().ToString("N")+".tmp");
            bool created=false;
            try{
                using(var output=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
                    created=true;
                    DiagnosticExports.Verify(output.SafeFileHandle,temp);
                    output.Write(bytes);
                    output.Flush(true);
                }
                token.ThrowIfCancellationRequested();
                File.Move(temp,final);
                created=false;
            }finally{if(created)File.Delete(temp);}
        }finally{while(pins.TryPop(out var pin))pin.Dispose();}
    }
}
