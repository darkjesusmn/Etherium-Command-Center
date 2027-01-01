using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Ecc.Desktop;

internal sealed partial class DesktopWindow
{
    private sealed record AgentApp(string Path,string Digest)
    {
        public string Name=>Digest=="package"?"Codex (Windows app)":System.IO.Path.GetFileName(Path);
    }

    // Separate per-user, per-provider records. The WebView only receives a display name.
    private static string ShortcutFile(string settings,string id)
    {
        if(!AgentIds.Contains(id))throw new InvalidDataException("Choose an existing provider.");
        if(!Directory.Exists(Path.GetDirectoryName(settings)))
            StorageInventory.CheckOwnership(Path.GetDirectoryName(Path.GetDirectoryName(settings))??throw new InvalidDataException());
        var dir=Directory.CreateDirectory(Path.GetDirectoryName(settings)!);
        var path=Path.Combine(dir.FullName,"DesktopApp-"+id+".dat");
        if(dir.Attributes.HasFlag(FileAttributes.ReparsePoint)||new FileInfo(path).LinkTarget!=null)
            throw new InvalidDataException("Use an ECC Config folder without links.");
        return path;
    }

    private static AgentApp? ReadShortcut(string settings,string id)
    {
        var path=ShortcutFile(settings,id);
        if(!File.Exists(path))return null;
        if(new FileInfo(path).Length>65536)throw new InvalidDataException("Choose the installed app again.");
        var plain=ProtectedData.Unprotect(File.ReadAllBytes(path),System.Text.Encoding.UTF8.GetBytes(id),DataProtectionScope.CurrentUser);
        try{return JsonSerializer.Deserialize<AgentApp>(plain)??throw new JsonException();}
        finally{CryptographicOperations.ZeroMemory(plain);}
    }

    private static Dictionary<string,string> AgentAppNames(string settings,string requestArea)
    {
        var names=new Dictionary<string,string>();
        foreach(var id in AgentIds){
            try{names[id]=ReadShortcut(settings,id)?.Name??"";}
            catch(Exception ex) when(ex is IOException or InvalidDataException or CryptographicException or JsonException or UnauthorizedAccessException){
                names[id]="";
                DesktopTrace.Log("ERROR",requestArea,"Relink the "+id+" application for this Windows account.");
            }
        }
        return names;
    }

    private static void SaveShortcut(string settings,string id,AgentApp? app)
    {
        var root=Path.GetDirectoryName(Path.GetDirectoryName(settings))??throw new InvalidDataException();
        StorageInventory.CheckOwnership(root);
        var path=ShortcutFile(settings,id);
        if(app==null){File.Delete(path);return;}
        var temp=path+"."+Guid.NewGuid().ToString("N");
        var plain=JsonSerializer.SerializeToUtf8Bytes(app);
        try{
            File.WriteAllBytes(temp,ProtectedData.Protect(plain,System.Text.Encoding.UTF8.GetBytes(id),DataProtectionScope.CurrentUser));
            StorageInventory.CheckOwnership(root);
            File.Move(temp,path,true);
        }finally{
            CryptographicOperations.ZeroMemory(plain);
            if(File.Exists(temp))File.Delete(temp);
        }
    }

    private static FileStream OpenSelectedApp(string path)
    {
        if(!Regex.IsMatch(path,@"\A[A-Za-z]:\\[^:<>""|?*\x00-\x1f]+\.exe\z",RegexOptions.IgnoreCase)||
           Path.GetFullPath(path)!=path||new DriveInfo(path[..3]).DriveType!=DriveType.Fixed)
            throw new InvalidDataException("Choose a local Windows .exe on a fixed drive.");
        for(FileSystemInfo? entry=new FileInfo(path);entry!=null;entry=entry is FileInfo f?f.Directory:((DirectoryInfo)entry).Parent)
            if(!entry.Exists||entry.Attributes.HasFlag(FileAttributes.ReparsePoint))
                throw new InvalidDataException("The executable is missing or behind a link. Choose the installed app again.");
        return new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read,65536,FileOptions.SequentialScan);
    }

    private static string? CodexPackage()
    {
        try{
            dynamic shell=Activator.CreateInstance(Type.GetTypeFromProgID("Shell.Application",true)!)!;
            foreach(dynamic item in shell.NameSpace("shell:AppsFolder").Items()){
                string? id=item.Path;
                if(id!=null&&Regex.IsMatch(id,@"\AOpenAI\.Codex_[a-z0-9]{13}![a-zA-Z0-9._-]+\z"))return id;
            }
        }catch(Exception ex){
            DesktopTrace.Log("DEBUG","AI Agents","Windows app discovery unavailable ("+ex.GetType().Name+"). Use the executable picker.");
        }
        return null;
    }

    private static string OfficialWebsite(string id)=>id switch{
        "chatgpt"=>"https://chatgpt.com/",
        "codex"=>"https://chatgpt.com/codex",
        "claude"=>"https://claude.ai/",
        "grok"=>"https://grok.com/",
        _=>throw new InvalidDataException("Use Open interface for the local web page.")
    };

    private static void SendToExplorer(string target)
    {
        // Route through the interactive Windows shell, never launch the selected
        // executable as a direct child of the potentially elevated ECC process.
        var windows=Environment.GetFolderPath(Environment.SpecialFolder.Windows);
        var start=new ProcessStartInfo(Path.Combine(windows,"explorer.exe")){
            UseShellExecute=false,WorkingDirectory=windows
        };
        start.ArgumentList.Add(target);
        using var process=Process.Start(start)??throw new InvalidDataException("Could not reach Windows Explorer.");
    }

    private async Task<object> AgentShortcut(string settings,string id,string op,Func<bool> current,CancellationToken token)
    {
        object Result(string appName="",bool cancelled=false)=>new{appName,cancelled};
        if(op=="UnlinkApp"){
            await Task.Run(()=>SaveShortcut(settings,id,null),token);
            return Result();
        }
        AgentApp? app=null;
        var website=op=="Website"?OfficialWebsite(id):null;
        if(op=="PickApp"){
            if(id=="codex"&&await Task.Run(CodexPackage,token) is string package){
                if(!current())return Result(cancelled:true);
                var choice=MessageBox.Show(this,"Link the installed Codex Windows app? Choose No to browse for a local executable.",
                    "Link Codex",MessageBoxButtons.YesNoCancel,MessageBoxIcon.Question);
                if(choice==DialogResult.Cancel)return Result(cancelled:true);
                if(choice==DialogResult.Yes)app=new(package,"package");
            }
            if(app==null){
                using var picker=new OpenFileDialog{Title="Choose a trusted "+id+" application",Filter="Windows application (*.exe)|*.exe",
                    CheckFileExists=true,Multiselect=false,RestoreDirectory=true,DereferenceLinks=false};
                if(!current()||picker.ShowDialog(this)!=DialogResult.OK)return Result(cancelled:true);
                var selected=picker.FileName;
                app=await Task.Run(()=>{
                    using var file=OpenSelectedApp(selected);
                    return new AgentApp(selected,Convert.ToHexString(SHA256.HashData(file)));
                },token);
            }
            if(!current())return Result(cancelled:true);
            await Task.Run(()=>SaveShortcut(settings,id,app),token);
            return Result(app.Name);
        }
        if(website==null)app=await Task.Run(()=>ReadShortcut(settings,id),token)??throw new InvalidDataException("Choose the installed app first.");
        var target=website??app!.Path;
        if(!current()||MessageBox.Show(this,"Open this "+id+" destination outside ECC?\n\n"+target+"\n\nOnly continue if you trust this destination.",
            "Etherium Command Center",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes)
            return Result(app?.Name??"",true);
        if(!current())return Result(cancelled:true);
        await Task.Run(()=>{
            if(website!=null)SendToExplorer(website);
            else if(app!.Digest=="package"){
                if(id!="codex"||target!=CodexPackage())throw new InvalidDataException("The Windows app changed. Link it again.");
                token.ThrowIfCancellationRequested();
                SendToExplorer("shell:AppsFolder\\"+target);
            }else{
                using var file=OpenSelectedApp(target);
                if(Convert.ToHexString(SHA256.HashData(file))!=app.Digest)
                    throw new InvalidDataException("The executable changed. Verify its update, then choose it again.");
                token.ThrowIfCancellationRequested();
                SendToExplorer(target);
            }
        },token);
        return Result(app?.Name??"");
    }
}
