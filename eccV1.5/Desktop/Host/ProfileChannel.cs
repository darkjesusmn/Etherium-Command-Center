using System.Diagnostics;
using System.Text;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;

namespace Ecc.Desktop;

// Only the packaged top-level UI gets this channel. No HTTP write endpoint.
internal sealed class ProfileChannel(string root, string dataRoot, CancellationToken token, ServerChannel servers)
{
    private readonly SemaphoreSlim gate = new(1);
    private int generation;
    private bool picking;
    // Only portable defaults can leave ECC through the template picker.
    internal static string ExportTemplate(JsonElement options){
        var text=options.GetProperty("template").GetString()??"";
        if(text.Length==0||Encoding.UTF8.GetByteCount(text)>16384)throw new InvalidDataException();
        using var parsed=JsonDocument.Parse(text,new JsonDocumentOptions{MaxDepth=3});
        var obj=parsed.RootElement;
        if(obj.GetProperty("format").GetString()!="ECC.Profile.v1"||obj.EnumerateObject().Count()!=5)throw new InvalidDataException();
        foreach(var key in new[]{"id","profile","prefix"}){
            var value=obj.GetProperty(key).GetString()??"";
            if(string.IsNullOrWhiteSpace(value)||value.Length>(key=="profile"?256:32)||value.Any(char.IsControl)||
                (key=="profile"&&(Path.IsPathRooted(value)||value.Contains('\\')))||
                (key!="profile"&&value.Any(c=>!char.IsAsciiLetterOrDigit(c)&&c is not ('-' or '_'))))throw new InvalidDataException();
        }
        var seen=new HashSet<string>(StringComparer.Ordinal);
        foreach(var item in obj.GetProperty("settings").EnumerateObject()){
            var value=item.Value;
            var option=value.ValueKind==JsonValueKind.String?value.GetString():null;
            bool valid=item.Name switch {
                "priority"=>option is "Default" or "Normal" or "Above normal" or "Below normal" or "High" or "Idle" or "Realtime",
                "protocol"=>option is "Console" or "RCON" or "Telnet" or "REST" or "HTTPS API" or "Disabled",
                "waiting" or "auto" or "drain" or "backup" or "monitor" or "useIntervals"=>value.ValueKind is JsonValueKind.True or JsonValueKind.False,
                "ram" or "remote" when option==""=>true,
                "ram" or "remote" or "port" or "capacity" or "restart" or "warning" or "save" or "retries" or "poll" or "cpu" or
                    "memory" or "restartDelay" or "idleFirst" or "idleEmpty"=>value.ValueKind==JsonValueKind.Number&&value.TryGetInt32(out var n)&&n>=0,
                _=>false
            };
            if(!valid||!seen.Add(item.Name))throw new InvalidDataException();
        }
        return text;
    }
    private async Task<string> ExportProfile(JsonElement options,int page,int requestId,string area){
        string Fail(string error){
            DesktopTrace.Log("ERROR",area,error);
            return JsonSerializer.Serialize(new{requestId,ok=false,error});
        }
        if(picking)return Fail("Another file picker is open.");
        picking=true;
        var elapsed=Stopwatch.StartNew();
        try{
            DesktopTrace.Log("DEBUG",area,"Validating a portable profile template.");
            var text=ExportTemplate(options);
            var name=options.GetProperty("filename").GetString()!;
            if(!System.Text.RegularExpressions.Regex.IsMatch(name,@"\A[a-zA-Z0-9_-]{1,32}\.ecc-profile\.json\z"))throw new InvalidDataException();
            await Task.Yield();
            using var picker=new SaveFileDialog{Title="Export profile template to a new file",InitialDirectory=dataRoot,
                FileName=name,Filter="ECC profile template (*.ecc-profile.json)|*.ecc-profile.json",DefaultExt="ecc-profile.json",
                AddToRecent=false,RestoreDirectory=true,DereferenceLinks=false,OverwritePrompt=false,CheckWriteAccess=false};
            if(page!=generation||token.IsCancellationRequested||picker.ShowDialog(Form.ActiveForm)!=DialogResult.OK||page!=generation){
                DesktopTrace.Log("CONTEXT",area,"Export cancelled. No profile changed.");
                return JsonSerializer.Serialize(new{requestId,ok=true,cancelled=true});
            }
            var path=picker.FileName;
            await Task.Run(()=>{
                var directory=Path.GetDirectoryName(path)!;
                if(!path.EndsWith(".ecc-profile.json",StringComparison.OrdinalIgnoreCase)||!AccessibleFolder(directory)||
                    path.AsSpan(2).Contains(':')||Path.GetFullPath(path).StartsWith(Path.Combine(dataRoot,"Profiles")+Path.DirectorySeparatorChar,StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException();
                // Publish only a fully flushed template. A collision must never replace another file.
                var temp=Path.Combine(directory,".ecc-export-"+Guid.NewGuid().ToString("N")+".tmp");
                bool created=false;
                try{
                    using(var stream=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
                        created=true;
                        stream.Write(Encoding.UTF8.GetBytes(text));
                        stream.Flush(true);
                    }
                    token.ThrowIfCancellationRequested();
                    File.Move(temp,path);
                    created=false;
                }finally{if(created)File.Delete(temp);}
            },token);
            DesktopTrace.Log("CONTEXT",area,"Saved portable profile settings. Paths and credentials were excluded.");
            return JsonSerializer.Serialize(new{requestId,ok=true,cancelled=false});
        }catch(InvalidDataException){return Fail("Check the profile template and select a new .ecc-profile.json file outside Profiles.");}
        catch(Exception){return Fail("Could not export. Choose a new filename in a writable local folder.");}
        finally{picking=false;DesktopTrace.Log("PERF",area,"Template export including file selection",elapsed.Elapsed.TotalMilliseconds);}
    }
    internal static bool IsProfileFolder(string path)
    {
        if(path.Length<3 || !char.IsAsciiLetter(path[0]) || path[1]!=':' ||
           !Path.IsPathFullyQualified(path) || path.AsSpan(2).ContainsAny(":*?\"<>|") ||
           path.Any(char.IsControl))return false;
        var full=Path.GetFullPath(path);
        if(new DriveInfo(Path.GetPathRoot(full)!).DriveType!=DriveType.Fixed)return false;
        var current=new DirectoryInfo(Path.GetPathRoot(full)!);
        foreach(string part in full[3..].Split('\\',StringSplitOptions.RemoveEmptyEntries)){
            current=new DirectoryInfo(Path.Combine(current.FullName,part));
            if(!current.Exists||current.Attributes.HasFlag(FileAttributes.ReparsePoint))return false;
        }
        return current.Exists;
    }
    // Serialized by the profile gate. Never cache saved profiles or credentials.
    private JsonElement defaults;

    private static bool AccessibleFolder(string path)
    {
        if(!IsProfileFolder(path))return false;
        // Directory.Exists can succeed without permission to list the folder.
        using var entries=Directory.EnumerateFileSystemEntries(path).GetEnumerator();
        entries.MoveNext();
        return true;
    }

    private static bool ValidSelection(string path,bool file,bool ini)
    {
        if(!file)return AccessibleFolder(path);
        if(ini&&!path.EndsWith(".ini",StringComparison.OrdinalIgnoreCase))return false;
        if(path.Length<3||path.AsSpan(2).ContainsAny(":*?\"<>|")||path.Any(char.IsControl)||
            !AccessibleFolder(Path.GetDirectoryName(path)??""))return false;
        try{
            return (File.GetAttributes(path)&(FileAttributes.ReparsePoint|FileAttributes.Directory))==0;
        }catch(FileNotFoundException){
            // Launch arguments may point at a cache or output file to be created by the game.
            return !ini;
        }
    }

    private async Task<string> BrowsePath(JsonElement options,int page,int requestId,string area)
    {
        if(picking)return JsonSerializer.Serialize(new{requestId,ok=false,error="A picker is already open."});
        picking=true;
        var elapsed=Stopwatch.StartNew();
        string Cancel(){
            DesktopTrace.Log("CONTEXT",area,"Path selection cancelled. Draft unchanged.");
            return JsonSerializer.Serialize(new{requestId,ok=true,directory=""});
        }
        string Fail(string error){
            DesktopTrace.Log("ERROR",area,error);
            return JsonSerializer.Serialize(new{requestId,ok=false,error});
        }
        try{
            // Leave the WebView callback before opening any modal dialog. No profile gate held.
            await Task.Yield();
            if(page!=generation||token.IsCancellationRequested)return Cancel();
            var initial=options.GetProperty("directory").GetString()?.Trim()??"";
            bool ini=options.TryGetProperty("ini",out var filter)&&filter.ValueKind==JsonValueKind.True;
            bool launch=options.TryGetProperty("launchPath",out var prompt)&&prompt.ValueKind==JsonValueKind.True;
            bool file=ini;
            var owner=Form.ActiveForm;
            if(launch&&!ini){
                DesktopTrace.Log("DEBUG",area,"Choosing a launch argument path type.");
                var choice=MessageBox.Show(owner,"Select a file path?\n\nYes = File\nNo = Folder","Select Path",
                    MessageBoxButtons.YesNoCancel,MessageBoxIcon.Question);
                if(choice is not (DialogResult.Yes or DialogResult.No))return Cancel();
                file=choice==DialogResult.Yes;
            }
            var start=await Task.Run(()=>{
                try{
                    if(AccessibleFolder(initial))return initial;
                    if((launch||ini)&&Path.GetDirectoryName(initial) is string parent&&AccessibleFolder(parent))return parent;
                }catch(Exception ex)when(ex is IOException or UnauthorizedAccessException or ArgumentException){
                    DesktopTrace.Log("DEBUG",area,"Initial path unavailable. Using the application folder.");
                }
                return root;
            },token);
            if(page!=generation||token.IsCancellationRequested)return Cancel();
            string directory;
            if(file){
                using var dialog=new OpenFileDialog{
                    Title=ini?"Select the active Project Zomboid server INI":"Select a launch argument file",
                    Filter=ini?"Server configuration (*.ini)|*.ini":"All files (*.*)|*.*",
                    InitialDirectory=start,CheckFileExists=ini,AddToRecent=false,RestoreDirectory=true,DereferenceLinks=false
                };
                DesktopTrace.Log("DEBUG",area,ini?"Opening the server INI picker.":"Opening the launch argument file picker.");
                if(dialog.ShowDialog(owner)!=DialogResult.OK)return Cancel();
                directory=dialog.FileName;
            }else{
                using var dialog=new FolderBrowserDialog {
                    Description=launch?"Select a launch argument folder":"Select a local folder",UseDescriptionForTitle=true,
                    InitialDirectory=start,ShowNewFolderButton=false,AddToRecent=false
                };
                DesktopTrace.Log("DEBUG",area,"Opening Windows folder picker.");
                if(dialog.ShowDialog(owner)!=DialogResult.OK)return Cancel();
                directory=dialog.SelectedPath;
            }
            if(!await Task.Run(()=>ValidSelection(directory,file,ini),token))
                return Fail(ini?"Choose an existing local INI without links.":"Choose a path in an accessible folder on a fixed local drive, without links or wildcards.");
            if(page!=generation||token.IsCancellationRequested)return Cancel();
            DesktopTrace.Log("CONTEXT",area,file?"Selected a local file path.":"Selected a local folder.");
            return JsonSerializer.Serialize(new{requestId,ok=true,directory});
        }catch(OperationCanceledException)when(token.IsCancellationRequested){
            return Cancel();
        }catch(Exception ex)when(ex is IOException or UnauthorizedAccessException or ArgumentException or
                InvalidOperationException or System.Runtime.InteropServices.ExternalException){
            return Fail("Could not open the picker or access the selected path. Check folder permissions or type the path manually.");
        }finally{
            picking=false;
            DesktopTrace.Log("PERF",area,"Path picker including operator response",elapsed.Elapsed.TotalMilliseconds);
        }
    }
    private string? catalogStamp;
    private string VerifyRequirements(string area)
    {
        var dir=Path.GetFullPath(Path.Combine(root,"Requirements"))+Path.DirectorySeparatorChar;
        using var manifest=JsonDocument.Parse(File.ReadAllBytes(Path.Combine(dir,"Windows-x64.json")));
        int checkedFiles=0,missing=0;
        foreach(var group in manifest.RootElement.GetProperty("Groups").EnumerateArray())
        foreach(var item in group.GetProperty("Required").EnumerateArray()){
            var path=Path.GetFullPath(Path.Combine(dir,group.GetProperty("Folder").GetString()!,item.GetString()!));
            if(!path.StartsWith(dir,StringComparison.OrdinalIgnoreCase))throw new InvalidDataException();
            checkedFiles++;
            if(new FileInfo(path) is not {Exists:true,Length:>0})missing++;
        }
        DesktopTrace.Log(missing==0?"CONTEXT":"ERROR",area,$"Checked {checkedFiles} runtime files. {missing} missing or empty.");
        return missing==0?$"All {checkedFiles} required runtime files are present and nonempty.":$"{missing} runtime files are missing or empty. Restart ECC to run automatic repair.";
    }
    private readonly SemaphoreSlim layouts = new(1);
    private int requests;
    internal bool Idle=>requests==0 && gate.CurrentCount==1 && layouts.CurrentCount==1;

    private string LayoutRequest(string type,JsonElement body,int requestId)
    {
        var dir=Directory.CreateDirectory(Path.Combine(dataRoot,"Config"));
        var file=Path.Combine(dir.FullName,"DesktopLayouts.json");
        var info=new FileInfo(file);
        if(dir.Attributes.HasFlag(FileAttributes.ReparsePoint)||info.LinkTarget!=null||
           (info.Exists&&info.Length>2*1024*1024))throw new InvalidDataException();
        var saved=info.Exists?JsonSerializer.Deserialize<Dictionary<string,JsonElement>>(File.ReadAllBytes(file))
            ??throw new InvalidDataException():new();
        if(type=="layout.load")return JsonSerializer.Serialize(new{requestId,ok=true,layouts=saved});
        var profile=body.GetProperty("profile");
        var id=profile.GetProperty("id").GetString();
        var layout=profile.GetProperty("layout");
        if(id is not {Length:>0 and <=128}||id.Any(char.IsControl)||layout.ValueKind!=JsonValueKind.Object)
            throw new InvalidDataException();
        saved[id]=layout;
        var bytes=JsonSerializer.SerializeToUtf8Bytes(saved);
        if(bytes.Length>2*1024*1024)throw new InvalidDataException();
        var temp=file+"."+Guid.NewGuid().ToString("N");
        try{
            File.WriteAllBytes(temp,bytes);
            File.Move(temp,file,true);
        }finally{if(File.Exists(temp))File.Delete(temp);}
        return JsonSerializer.Serialize(new{requestId,ok=true});
    }

    public async Task Attach(CoreWebView2 core, Uri home)
    {
        await core.AddScriptToExecuteOnDocumentCreatedAsync("window.eccProfileStore=true");
        core.NavigationStarting += (_, _) => generation++;
        core.WebMessageReceived += async (_, e) =>
        {
            if(servers.UpdateClosing)return;
            if (!Uri.TryCreate(e.Source, UriKind.Absolute, out var source) ||
                source.GetLeftPart(UriPartial.Path) != home.GetLeftPart(UriPartial.Path)) return;
            int page = generation;
            int requestId = 0;
            bool config = false;
            bool joinRead = false;
            bool verifyRead = false;
            var timer=Stopwatch.StartNew();
            string area="Desktop request";
            string response;
            requests++;
            try
            {
                var json = e.WebMessageAsJson;
                if (json.Length > 8*1024*1024) throw new InvalidDataException();
                using var request = json.Length>65536 ? await Task.Run(()=>JsonDocument.Parse(json),token) : JsonDocument.Parse(json);
                var body = request.RootElement;
                // Frame controls and sensor requests use string messages on this same WebView.
                if(body.ValueKind!=JsonValueKind.Object)return;
                var type = body.GetProperty("type").GetString()!;
                joinRead = type == "profiles.join";
                verifyRead = type == "profiles.verify";
                if(type is "lan.settings" or "lan.result")return;
                if (type.StartsWith("server.", StringComparison.Ordinal) || type.StartsWith("tools.",StringComparison.Ordinal) || type is "discord.request" or "agent.request" or "agent.layout" or "settings.request" or "settings.draft" or "lifetime.request") return;
                if(type=="desktop.diagnostic"){
                    if(json.Length>2048)return;
                    var level=body.GetProperty("level").GetString();
                    var component=body.GetProperty("area").GetString();
                    var message=body.GetProperty("description").GetString();
                    if(level is "DEBUG" or "CONTEXT" or "ERROR" or "PERF" or "WARN" &&
                       component is {Length:>0 and <=64} && message is {Length:>0 and <=400} &&
                       !component.Any(char.IsControl) && !message.Any(char.IsControl))
                        DesktopTrace.Log(level,body.TryGetProperty("requestId",out var traceId) &&
                            traceId.ValueKind==JsonValueKind.Number && traceId.TryGetInt32(out var correlation) && correlation>0
                            ? DesktopTrace.Context(component,correlation,default) : component,message,body.TryGetProperty("durationMs",out var ms) &&
                            ms.ValueKind==JsonValueKind.Number && ms.TryGetDouble(out var elapsed)?elapsed:null);
                    return;
                }
                requestId = body.GetProperty("requestId").GetInt32();
                if(type=="profiles.export"){
                    if(json.Length>65536)throw new InvalidDataException();
                    area=DesktopTrace.Context("Profile export",requestId,default);
                    response=await ExportProfile(body.GetProperty("profile"),page,requestId,area);
                    if(!token.IsCancellationRequested&&page==generation)core.PostWebMessageAsJson(response);
                    return;
                }
                if(type=="profiles.browse"){
                    area=DesktopTrace.Context("Profile path picker",requestId,default);
                    if(json.Length>65536)throw new InvalidDataException();
                    response=await BrowsePath(body.GetProperty("profile"),page,requestId,area);
                    if(!token.IsCancellationRequested&&page==generation)core.PostWebMessageAsJson(response);
                    return;
                }
                if(type is "layout.load" or "layout.save"){
                    area=DesktopTrace.Context("Desktop personalization",requestId,default);
                    if(json.Length>65536)throw new InvalidDataException();
                    DesktopTrace.Log("DEBUG",area,"Queued a local layout request.");
                    await layouts.WaitAsync(token);
                    try{
                        response=await Task.Run(()=>LayoutRequest(type,body,requestId),token);
                    }finally{layouts.Release();}
                    DesktopTrace.Log("CONTEXT",area,type=="layout.load"?"Read desktop layouts.":"Saved this profile's desktop layout.");
                    DesktopTrace.Log("PERF",area,"Layout storage including queue time",timer.Elapsed.TotalMilliseconds);
                    if(!token.IsCancellationRequested&&page==generation)core.PostWebMessageAsJson(response);
                    return;
                }
                if(type=="desktop.verify"){
                    area=DesktopTrace.Context("Prerequisites",requestId,default);
                    DesktopTrace.Log("DEBUG",area,"Checking portable runtime files against the local inventory.");
                    var summary=await Task.Run(()=>VerifyRequirements(area),token);
                    DesktopTrace.Log("PERF",area,"Checked installed runtime files",timer.Elapsed.TotalMilliseconds);
                    if(!token.IsCancellationRequested&&page==generation)core.PostWebMessageAsJson(JsonSerializer.Serialize(new{requestId,ok=true,summary}));
                    return;
                }
                config = type.StartsWith("config.", StringComparison.Ordinal);
                if (type is not ("config.save" or "config.parse") && json.Length > 65536) throw new InvalidDataException();
                string action = type switch {
                    "config.parse" => "Parse", "profiles.launcher" => "Launcher", "profiles.credentials" => "Credentials",
                    "config.list" => "List", "config.read" => "Read", "config.save" => "Save",
                    "config.history"=>"History","config.preview"=>"Preview","config.revert"=>"Revert",
                    "profiles.checklauncher"=>"CheckLauncher", "profiles.inspectsetup"=>"InspectSetup",
                    "profiles.create" => "Create", "profiles.update" => "Update", "profiles.list" => "List",
                    "profiles.remove"=>"Remove","profiles.restore"=>"Restore","profiles.rename"=>"Rename",
                    "profiles.recoveries"=>"Recoveries","profiles.verify"=>"Verify","profiles.join"=>"Join",
                    "profiles.defaults" => "Defaults", _ => throw new InvalidDataException()
                };
                bool maintenance=action is "Launcher" or "Credentials";
                bool identity=action is "Rename" or "Remove" or "Restore";
                bool hasBody=config || maintenance || identity || action is "Create" or "Update" or "Verify" or "Join" or "Recoveries" or "CheckLauncher" or "InspectSetup";
                var payload=hasBody?body.GetProperty("profile"):default;
                if(action=="InspectSetup"&&(payload.ValueKind!=JsonValueKind.Object||payload.EnumerateObject().Count()!=3||
                    !new[]{"id","directory","route"}.All(k=>payload.TryGetProperty(k,out var v)&&v.ValueKind==JsonValueKind.String)))
                    throw new InvalidDataException();
                area=DesktopTrace.Context((config?"Config Editor":"Profiles")+" · "+action,requestId,payload);
                DesktopTrace.Log("DEBUG",area,"Request received. Waiting for access to local files.");
                // Bound queued reads separately so the 65 s worker still fits the UI's 90 s deadline.
                if(joinRead){
                    if(!await gate.WaitAsync(TimeSpan.FromSeconds(15),token))
                        throw new TimeoutException();
                }else await gate.WaitAsync(token);
                try
                {
                    if (page != generation) return;
                    long waited=timer.ElapsedMilliseconds;
                    // PowerShell dictionary lookup is case insensitive. Reserve before
                    // dispatch even for a malformed variant of this restricted patch.
                    bool ascendedMods=action=="Update"&&payload.EnumerateObject().Any(field=>
                        field.Name.Equals("changes",StringComparison.OrdinalIgnoreCase)&&field.Value.ValueKind==JsonValueKind.Object&&
                        field.Value.EnumerateObject().Any(change=>change.Name.Equals("ascendedMods",StringComparison.OrdinalIgnoreCase)));
                    var key=maintenance || identity || action=="Revert" || ascendedMods ? payload.GetProperty("prefix").GetString()! : "";
                    if(ascendedMods&&(string.IsNullOrWhiteSpace(key)||payload.EnumerateObject().Count(f=>f.Name.Equals("prefix",StringComparison.OrdinalIgnoreCase))!=1))
                        throw new InvalidDataException();
                    bool reserve=identity || action=="Revert" || ascendedMods || maintenance && payload.GetProperty("mode").GetString()!="inspect";
                    if(reserve && !servers.BeginProfileChange(key,action=="Revert"||ascendedMods)){
                        DesktopTrace.Log("ERROR",area,"Profile change blocked by Server Control.");
                        response=JsonSerializer.Serialize(new { requestId,ok=false,error="Stop this server and wait for active operations to finish." });
                    }else{
                        try{
                            var owners=action=="Revert"?servers.ConfigOwners():null;
                            Task<string> Execute()=>Task.Run(()=>{
                                var input=hasBody?payload.GetRawText():"";
                                if(config&&(action is "Save" or "Revert")&&payload.EnumerateObject().Any(k=>k.Name.Equals("lanActor",StringComparison.OrdinalIgnoreCase)))
                                    throw new InvalidDataException();
                                if(owners!=null){
                                    var fields=new Dictionary<string,object>(StringComparer.OrdinalIgnoreCase){{"activeOwners",owners}};
                                    foreach(var field in payload.EnumerateObject())fields.Add(field.Name,field.Value);
                                    input=JsonSerializer.Serialize(fields);
                                }
                                return Run(config,action,input,requestId,area);
                            },token);
                            if(identity){
                                await layouts.WaitAsync(token);
                                try{
                                    var next=action=="Rename"?payload.GetProperty("newPrefix").GetString():null;
                                    response=await servers.ChangeIdentity(key,next,action,requestId,Execute);
                                }finally{layouts.Release();}
                            }else response=await Execute();
                        }
                        finally{if(reserve)servers.EndProfileChange(key);}
                    }
                    DesktopTrace.Log("PERF",area,$"File access queue took {waited} ms. Total including PowerShell worker",timer.Elapsed.TotalMilliseconds);
                }
                finally { gate.Release(); }
            }
            catch (Exception ex)
            {
                if (token.IsCancellationRequested) return;
                if(joinRead || verifyRead){
                    // The queue deadline expires before dispatch. Cancellation here
                    // comes from the isolated worker deadline, after dispatch. Neither
                    // case has a worker result we could safely report as verified.
                    var code=ex switch {
                        TimeoutException=>"profile_busy",
                        OperationCanceledException=>"profile_timeout",
                        _=>"profile_unavailable"
                    };
                    var guidance=DesktopTrace.Failure(area,code,timer.Elapsed.TotalMilliseconds);
                    response=ReadFailure(requestId,joinRead,guidance,code is "profile_busy" or "profile_timeout");
                }else{
                    DesktopTrace.Log("ERROR",area,"Local request failed ("+ex.GetType().Name+"). Check worker availability and folder permissions.",timer.Elapsed.TotalMilliseconds);
                    response = JsonSerializer.Serialize(new { requestId, ok=false, error=config ?
                        "Config request interrupted. Check the file on disk before retrying." : ex is OperationCanceledException ?
                        "Profile operation timed out. Reload to check saved profiles." :
                        "Could not read the ECC profile service response. Check the desktop package and profile permissions." });
                }
            }
            finally{requests--;}
            if (!token.IsCancellationRequested && page == generation)
                core.PostWebMessageAsJson(response);
        };
    }

    // Access is serialized by gate. Keep only the PowerShell process, never
    // documents or authorization decisions. Never replay a failed file write.
    private Task<Process>? editor;
    private long lastEditorUse;
    private void PrepareEditor()
    {
        lastEditorUse=Environment.TickCount64;
        if(editor!=null || token.IsCancellationRequested)return;
        editor=Task.Run(StartEditor);
        _=ExpireEditor(editor);
    }
    private static void ReleaseEditor(Process worker){
        try{
            if(!worker.HasExited){
                worker.StandardInput.Close();
                if(!worker.WaitForExit(500))worker.Kill(true);
            }
        }catch(Exception ex){
            DesktopTrace.Log("ERROR","Config Editor","Worker release failed ("+ex.GetType().Name+").");
        }finally{worker.Dispose();}
    }
    private async Task ExpireEditor(Task<Process> session){
        Process worker;
        try{worker=await session.ConfigureAwait(false);}
        catch{_=Interlocked.CompareExchange(ref editor,null,session);return;}
        while(true){
            try{await Task.Delay(60000,token).ConfigureAwait(false);}
            catch(OperationCanceledException){}
            await gate.WaitAsync().ConfigureAwait(false);
            try{
                if(editor!=session)return;
                if(!token.IsCancellationRequested && Environment.TickCount64-lastEditorUse<60000)continue;
                editor=null;
                await Task.Run(()=>ReleaseEditor(worker)).ConfigureAwait(false);
                DesktopTrace.Log("CONTEXT","Config Editor","Released the idle configuration worker.");
                return;
            }finally{gate.Release();}
        }
    }
    private async Task<Process> StartEditor(){
        const string area="Config Editor · startup";
        var clock=Stopwatch.StartNew();
        DesktopTrace.Log("DEBUG",area,"Opening an isolated local worker.");
        Process? worker=null;
        try{
            using var deadline=CancellationTokenSource.CreateLinkedTokenSource(token);
            deadline.CancelAfter(TimeSpan.FromSeconds(65));
            deadline.Token.ThrowIfCancellationRequested();
            worker=Process.Start(WorkerInfo(true,"Session"))??throw new InvalidOperationException();
            _=worker.StandardError.BaseStream.CopyToAsync(Stream.Null);
            using var packet=JsonDocument.Parse(await worker.StandardOutput.ReadLineAsync(deadline.Token)??throw new EndOfStreamException());
            DesktopTrace.Worker(packet.RootElement,area,"ConfigBridge.ps1");
            if(!packet.RootElement.GetProperty("ok").GetBoolean())throw new InvalidDataException();
            DesktopTrace.Log("CONTEXT",area,"Configuration tools ready. Each request will recheck the saved profile and files.");
            return worker;
        }catch(Exception ex){
            if(worker!=null)ReleaseEditor(worker);
            DesktopTrace.Log("ERROR",area,"Configuration worker failed to start ("+ex.GetType().Name+").");
            throw;
        }finally{DesktopTrace.Log("PERF",area,"Worker launch through module readiness",clock.Elapsed.TotalMilliseconds);}
    }
    private async Task<string> RunEditor(string action,string input,Func<bool>? authorized){
        PrepareEditor();
        var session=editor??throw new OperationCanceledException();
        var worker=await session;
        // A cold start can outlast the browser grant. Refuse before writing
        // anything to the shared worker and keep it available for other users.
        token.ThrowIfCancellationRequested();
        if(authorized!=null&&!authorized())throw new LanAccountException("Config access ended while the editor was starting. Nothing was sent. Sign in again and reopen the file.");
        try{
            using var deadline=CancellationTokenSource.CreateLinkedTokenSource(token);
            deadline.CancelAfter(TimeSpan.FromSeconds(65));
            // Raw JSON strings cannot contain unescaped line breaks.
            string line=action+"\t"+input.Replace('\r',' ').Replace('\n',' ');
            await worker.StandardInput.WriteLineAsync(line.AsMemory(),deadline.Token);
            await worker.StandardInput.FlushAsync(deadline.Token);
            return await worker.StandardOutput.ReadLineAsync(deadline.Token)??throw new EndOfStreamException();
        }catch{
            editor=null;
            ReleaseEditor(worker);
            throw;
        }finally{lastEditorUse=Environment.TickCount64;}
    }
    internal async Task<string> BrowserConfig(string operation,string input,Func<bool> current,CancellationToken cancel)
    {
        await gate.WaitAsync(cancel).ConfigureAwait(false);
        try{
            token.ThrowIfCancellationRequested();
            bool Authorized()=>!cancel.IsCancellationRequested&&current();
            var area="Browser Config Editor · "+operation;
            var start=Stopwatch.GetTimestamp();
            DesktopTrace.Log("DEBUG",area,"Checking the signed-in account before preparing the config worker.");
            try{
                if(!Authorized())throw new LanAccountException("Config permission or session expired in the editor queue. Sign in and check access before retrying.");
                DesktopTrace.Log("CONTEXT",area,"The queued request is allowed. ECC will check access again when the worker is ready.");
                return await Run(true,operation,input,0,area,Authorized).ConfigureAwait(false);
            }catch(LanAccountException e){
                DesktopTrace.Log("ERROR",area,e.Message);
                throw;
            }finally{DesktopTrace.Log("PERF",area,"Browser config dispatch and response",Stopwatch.GetElapsedTime(start).TotalMilliseconds);}
        }finally{gate.Release();}
    }
    // The connection card only renders messages with one of these two prefixes.
    // Supply the host's fixed explanation, never a worker exception or file path.
    private static string ReadFailure(int requestId,bool join,string guidance,bool timedOut=false){
        string prefix=join?(timedOut?"Join lookup timed out. ":"Join lookup failed. "):"";
        return JsonSerializer.Serialize(new {requestId,ok=false,reported=true,error=prefix+guidance});
    }
    private async Task<string> Run(bool config, string action, string input, int requestId,string area,Func<bool>? authorized=null)
    {
        string? stamp=null;
        if(!config && action=="List"){
            var bytes=await File.ReadAllBytesAsync(Path.Combine(root,"Config","DefaultProfileTemplates.json"),token);
            stamp=Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(bytes));
        }
        bool refresh=stamp!=null && stamp==catalogStamp && defaults.ValueKind==JsonValueKind.Array;
        if(refresh)DesktopTrace.Log("DEBUG",area,"Reusing unchanged game defaults. Reading every saved profile from disk.");
        string output=config?await RunEditor(action,input,authorized):await RunProfile(refresh?"Refresh":action,input);
        using var result=JsonDocument.Parse(output);
        var reply=result.RootElement;
        var guidance=DesktopTrace.Worker(reply,area,config?"ConfigBridge.ps1":"ProfileBridge.ps1");
        if (!reply.GetProperty("ok").GetBoolean()){
            // Worker already recorded the correlated ERROR and timing. Re-logging
            // the raw response here would both duplicate it and lose the field.
            if(!config && action is ("Join" or "Verify")){
                if(guidance==null && action=="Join")
                    return JsonSerializer.Serialize(new {requestId,ok=false,reported=true,error=DesktopTrace.JoinFailure(reply.TryGetProperty("error",out var old)&&old.ValueKind==JsonValueKind.String?old.GetString():null)});
                return ReadFailure(requestId,action=="Join",guidance??DesktopTrace.FailureMessage("profile_unavailable"));
            }
            // The UI keeps its field-level guidance. The safe host diagnosis
            // has already reached the journal and is the only Program alert.
            return JsonSerializer.Serialize(new { requestId, ok=false,reported=true,error=reply.GetProperty("error").GetString()??guidance });
        }
        if(!config&&(action=="Create"||action=="List"&&reply.GetProperty("profiles").GetArrayLength()>0))PrepareEditor();
        return BuildResponse(config,action,requestId,area,reply,refresh,stamp);
    }
    private ProcessStartInfo WorkerInfo(bool config,string action){
        var info = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe"))
        {
            WorkingDirectory=root, UseShellExecute=false, CreateNoWindow=true,
            RedirectStandardInput=true, RedirectStandardOutput=true, RedirectStandardError=true,
            StandardInputEncoding=new UTF8Encoding(false), StandardOutputEncoding=Encoding.UTF8
        };
        info.Environment.Remove("PSModulePath");
        foreach (string arg in new[]{"-NoLogo","-NoProfile","-NonInteractive","-ExecutionPolicy","Bypass",
            "-File",Path.Combine(root,"Desktop",config ? "ConfigBridge.ps1" : "ProfileBridge.ps1"),"-Action",action,"-Root",dataRoot})
            info.ArgumentList.Add(arg);
        return info;
    }
    // Only a fresh, validated host reply can select server folders. Project
    // the two required fields here so other profile settings stay in this channel.
    internal async Task<StorageInventory.Locations> ReadStorageAsync(CancellationToken cancel){
        await gate.WaitAsync(cancel).ConfigureAwait(false);
        try{
            using var result=JsonDocument.Parse(await RunProfile("Refresh","",cancel).ConfigureAwait(false));
            var reply=result.RootElement;
            if(!reply.GetProperty("ok").GetBoolean())throw new InvalidDataException();
            return StorageInventory.ProjectLocations(reply);
        }finally{gate.Release();}
    }
    private async Task<string> RunProfile(string action,string input,CancellationToken cancel=default){
        cancel.ThrowIfCancellationRequested();
        using var process = Process.Start(WorkerInfo(false,action)) ?? throw new InvalidOperationException();
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(token,cancel);
        timeout.CancelAfter(TimeSpan.FromSeconds(65));
        try
        {
            var stdout = process.StandardOutput.ReadToEndAsync();
            var stderr = process.StandardError.BaseStream.CopyToAsync(Stream.Null);
            await process.StandardInput.WriteAsync(input.AsMemory(),timeout.Token);
            process.StandardInput.Close();
            await process.WaitForExitAsync(timeout.Token);
            await stderr;
            var output=await stdout;
            if(process.ExitCode!=0)throw new InvalidDataException();
            return output;
        }
        finally { if (!process.HasExited) process.Kill(true); }
    }
    private string BuildResponse(bool config,string action,int requestId,string area,JsonElement reply,bool refresh,string? stamp){
            DesktopTrace.Log("CONTEXT",area,action is "Save" or "Create" or "Update" or "Revert"?"Local storage confirmed the write.":"Local storage returned the requested data.");
            if (config)
                return action == "List"
                    ? JsonSerializer.Serialize(new { requestId, ok=true, files=reply.GetProperty("files") })
                    : JsonSerializer.Serialize(new { requestId, ok=true, document=reply.GetProperty("document") });
            if(action=="InspectSetup"){
                var inspection=reply.GetProperty("detail");
                var status=inspection.GetProperty("status").GetString();
                if(status is not ("empty" or "ready" or "incomplete" or "blocked"))throw new InvalidDataException();
                DesktopTrace.Log(status=="blocked"?"WARN":"CONTEXT",area,"Setup folder check · "+status);
                return JsonSerializer.Serialize(new {requestId,ok=true,detail=inspection});
            }
            if(action=="CheckLauncher")return JsonSerializer.Serialize(new {requestId,ok=true});
            if(action=="Recoveries")return JsonSerializer.Serialize(new {requestId,ok=true,copies=reply.GetProperty("copies"),skipped=reply.GetProperty("skipped")});
            if(action=="Remove")return JsonSerializer.Serialize(new {requestId,ok=true,removed=reply.GetProperty("removed")});
            if(action is "Launcher" or "Credentials" or "Verify" or "Join"){
                var detail=reply.GetProperty("detail");
                DesktopTrace.Log("CONTEXT",area,"Profile maintenance result · "+detail.GetProperty(action=="Launcher"?"state":"status").GetString());
                return JsonSerializer.Serialize(new {requestId,ok=true,profile=reply.GetProperty("profile"),detail});
            }
            if (action is "Create" or "Update" or "Rename" or "Restore")
                return JsonSerializer.Serialize(new { requestId, ok=true, profile=reply.GetProperty("profile") });
            if (action == "List"){
                if(!refresh){
                    defaults=reply.GetProperty("defaults").Clone();
                    catalogStamp=stamp;
                }
                var rows=reply.GetProperty("profiles");
                var issues=reply.GetProperty("issues");
                if(issues.GetArrayLength()>0)
                    DesktopTrace.Log("WARN",area,$"Loaded {rows.GetArrayLength()} profiles. Skipped {issues.GetArrayLength()} files. Review the profile library for details.");
                return JsonSerializer.Serialize(new { requestId, ok=true, profiles=rows, defaults, issues });
            }
            return JsonSerializer.Serialize(new { requestId, ok=true, profiles=reply.GetProperty("profiles") });
    }
}
