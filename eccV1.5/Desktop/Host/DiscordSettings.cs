using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Ecc.Desktop;

internal sealed partial class DiscordChannel
{
    private sealed record EmbedField(string name,string value,bool inline=false);
    private sealed record Embed(string title="",string description="",string color="#5865F2",string footer="",
        string image="",string thumbnail="",EmbedField[]? fields=null);
    private sealed record Rule(string id,bool enabled,string trigger,string match,string response,int cooldown,
        string? channelId=null,bool ai=false,Embed? embed=null,string category="",string[]? roleIds=null);
    internal const int MaxSettingsBytes=64*1024*1024;
    private const int MaxReplyRules=1000;
    private sealed record Route(string id,string name="",bool commands=false,bool replies=false,bool notices=false,string[]? prefixes=null);
    private sealed record Settings(string channelId,string commandPrefix,bool commandsEnabled,string[] allowedUsers,
        string[] allowedCommands,string[] prefixes,Rule[] replies,Route[]? channels=null,string? aiModel=null,string? aiInstructions=null,Dictionary<string,string[]>? available=null,
        Dictionary<string,Dictionary<string,string>>? aliases=null,bool connectOnStartup=false,bool webhookFallback=false,string webhookName="",
        Dictionary<string,string>? templates=null);
    private static readonly string[] verbs=["start","stop","restart","save","status","players","info","version"];
    private static readonly HashSet<string> builtins=new(
        new[]{"online","offline","help","cooldown","Joinable","ReadyTimeout","RestartWarning","error","offlineStatus","launcherPending","unknownPlayers"}
        .Concat(verbs.SelectMany(v=>new[]{"received_"+v,v})),StringComparer.Ordinal);
    private static bool KnownReply(string key){
        var parts=key.Split(':');
        return builtins.Contains(parts[0])&&(parts.Length==1||parts.Length==4&&
            Regex.IsMatch(key,@"\A[a-z_]{1,32}:[a-z_]{1,32}:(?:line|Caution|[A-Za-z]+Lead):[0-9]{1,3}\z"));
    }
    internal string RenderVariant(string key,string original,JsonElement parts){
        var edits=account.settings.templates;
        if(edits==null||edits.Count==0||parts.ValueKind!=JsonValueKind.Object||
            !parts.TryGetProperty("index",out var index)||!parts.TryGetProperty("event",out var kind))return original;
        var rootKey=key+":"+kind.GetString()+":";
        var changed=edits.TryGetValue(rootKey+"line:"+index,out var line);
        var aside=parts.GetProperty("aside").GetString()??"";
        if(parts.TryGetProperty("pool",out var pool)&&parts.TryGetProperty("asideIndex",out var slot)&&
            edits.TryGetValue(rootKey+pool.GetString()+":"+slot,out var replacement)){
            aside=replacement;
            changed=true;
        }
        if(!changed)return original;
        var fields=parts.GetProperty("fields");
        var facts=line==null?parts.GetProperty("facts").GetString():Regex.Replace(line,@"\{([a-zA-Z0-9_]+)\}",
            m=>fields.TryGetProperty(m.Groups[1].Value,out var field)?field.GetString()??"":m.Value);
        var result=string.Join(" ",new[]{facts,parts.GetProperty("readiness").GetString(),aside}.Where(v=>!string.IsNullOrWhiteSpace(v)));
        if(result.Length is >0 and <=2000)return result;
        DesktopTrace.Log("WARN","Discord","Rotating line exceeded the message limit. Using the original response.");
        return original;
    }
    // Single pass so braces inside server-generated values never become instructions.
    internal string RenderReply(string key,string original,string prefix="",string command="",string requester=""){
        if(account.settings.templates?.TryGetValue(key,out var template)!=true)return original;
        if(!Regex.IsMatch(requester,@"\A[\p{L}\p{N}_. -]{1,32}\z"))requester="A Discord player";
        var text=Regex.Replace(template!,@"\{(message|prefix|command|requester)\}",m=>m.Groups[1].Value switch{
            "message"=>original,"prefix"=>prefix,"command"=>command,_=>requester});
        if(text.Length<=2000&&!string.IsNullOrWhiteSpace(text))return text;
        DesktopTrace.Log("WARN","Discord","Edited reply was empty or exceeded Discord's limit after expansion. Using the original message.");
        return original;
    }
    private Settings CommandCatalog(Account account){
        var map=new Dictionary<string,string[]>();
        var aliases=new Dictionary<string,Dictionary<string,string>>();
        var dir=new DirectoryInfo(Path.Combine(dataRoot,"Profiles"));
        if(account.settings.prefixes.Length>0&&dir.Exists&&!dir.Attributes.HasFlag(FileAttributes.ReparsePoint)){
            foreach(var file in dir.EnumerateFiles("*.json")){
                if(file.Length>4000000||file.Attributes.HasFlag(FileAttributes.ReparsePoint))continue;
                var bytes=File.ReadAllBytes(file.FullName);
                var hash=Convert.ToHexString(SHA256.HashData(bytes));
                var key=account.settings.prefixes.FirstOrDefault(k=>account.revisions[k]==hash);
                if(key==null)continue;
                using var json=JsonDocument.Parse(System.Text.Encoding.UTF8.GetString(bytes).TrimStart('\uFEFF'));
                var definitions=json.RootElement.EnumerateObject().FirstOrDefault(p=>p.Name.Equals("Commands",StringComparison.OrdinalIgnoreCase)).Value;
                var keys=definitions.ValueKind==JsonValueKind.Object?definitions.EnumerateObject().Select(p=>p.Name.ToLowerInvariant()).ToArray():[];
                var allowed=Commands.Where(x=>x is not ("info" or "version") &&
                    (keys.Length==0?x!="save":x=="players"||keys.Contains(x))).ToList();
                if(keys.Length>0){
                    static string? Field(JsonElement obj,string name){
                        if(obj.ValueKind!=JsonValueKind.Object)return null;
                        var value=obj.EnumerateObject().FirstOrDefault(p=>p.Name.Equals(name,StringComparison.OrdinalIgnoreCase)).Value;
                        return value.ValueKind==JsonValueKind.String?value.GetString():null;
                    }
                    var game=Field(json.RootElement,"KnownGame");
                    var names=new Dictionary<string,string>();
                    foreach(var definition in definitions.EnumerateObject()){
                        var d=definition.Value;
                        // Only translate declarative, read-only aliases. Never forward profile text.
                        var name=definition.Name.ToLowerInvariant();
                        var target=Field(d,"Type")?.ToLowerInvariant();
                        if(names.Count<32 && target is ("status" or "players") && allowed.Contains(target)
                            && !Commands.Contains(name) && Regex.IsMatch(name,@"\A[a-z]{1,32}\z")
                            && name is not ("help" or "commands" or "kick" or "ban" or "tp" or "teleport" or "op" or "deop" or "whitelist" or "give" or "take")
                            && d.EnumerateObject().Count()==1)names[name]=target;
                        if(game=="Palworld"&&definition.Name.ToLowerInvariant()=="info"&&Field(d,"Type")=="Rest"&&
                           Field(d,"Method")=="GET"&&Field(d,"Endpoint") is "/v1/api/info" or "/v1/api/server/info")allowed.Add("info");
                        if(game=="7DaysToDie"&&definition.Name.ToLowerInvariant()=="version"&&Field(d,"Type")=="Telnet"&&
                           Field(d,"Command")=="version")allowed.Add("version");
                    }
                    if(names.Count>0)aliases[key]=names;
                }
                map[key]=allowed.ToArray();
            }
        }
        return account.settings with {available=map,aliases=aliases};
    }
    private static Route[] Routes(Settings s)=>s.channels is {Length:>0}?s.channels:[new Route(s.channelId,"",true,true)];
    private static bool Applies(Route r,string prefix)=>r.prefixes is not {Length:>0}||r.prefixes.Contains(prefix);
    private static void ValidateEmbed(Embed? card,bool manual=false){
        if(card==null)return;
        bool Image(string url)=>string.IsNullOrEmpty(url)||url=="patch"||manual&&url=="upload"||
            url.Length<=1024&&Uri.TryCreate(url,UriKind.Absolute,out var uri)&&uri.Scheme=="https"&&uri.UserInfo.Length==0;
        var fields=card.fields??[];
        if(card.title==null||card.description==null||card.footer==null||card.color==null||
           card.title.Length>256||card.description.Length>4096||card.footer.Length>2048||
           !Regex.IsMatch(card.color,@"\A#[0-9a-fA-F]{6}\z")||!Image(card.image)||!Image(card.thumbnail)||
           fields.Length>25||fields.Any(f=>f==null||string.IsNullOrWhiteSpace(f.name)||f.name.Length>256||
              string.IsNullOrWhiteSpace(f.value)||f.value.Length>1024)||
           fields.Sum(f=>f.name.Length+f.value.Length)+card.title.Length+card.description.Length+card.footer.Length>6000||
           string.IsNullOrWhiteSpace(card.title+card.description+card.footer+card.image+card.thumbnail)&&fields.Length==0)
            throw new InvalidDataException("Check the embed content, color, image links and field lengths.");
    }
    private sealed record Account(Settings settings,string token,Dictionary<string,string> revisions,string webhook="",bool webhookNotices=false);
    private static readonly string[] Commands=["status","players","start","stop","restart","save","info","version"];
    private static readonly Regex Snowflake=new(@"\A[0-9]{15,20}\z");
    private static readonly Regex Prefix=new(@"\A[A-Z0-9_-]{1,32}\z");
    private Account account=new(new Settings("","!",false,[],[],[],[]),"",new());
    private string settingsRevision=Guid.NewGuid().ToString("N");
    private string? pollSettings;
    // The worker keeps one validated policy per connection. Acknowledge a revision
    // only after a successful exchange, so a failed poll retries the whole update.
    private async Task<JsonElement> PollWithSettings(string channelId){
        var revision=settingsRevision;
        var settings=revision==pollSettings||commandSettings==null?null:commandSettings with {templates=null};
        var result=await Exchange(new {action="Poll",channelId,revision,settings});
        pollSettings=revision;
        return result;
    }
    private bool loaded;
    private string ConfigFile(){
        var dir=Path.Combine(dataRoot,"Config");
        if(!Path.IsPathFullyQualified(dir)||dir.StartsWith(@"\\")||new DriveInfo(Path.GetPathRoot(dir)!).DriveType!=DriveType.Fixed)
            throw new InvalidDataException("Discord requires local configuration storage.");
        if(!Directory.Exists(dir))StorageInventory.CheckOwnership(dataRoot);
        Directory.CreateDirectory(dir);
        var path=Path.Combine(dir,"DesktopDiscord.dat");
        if((File.GetAttributes(dir)&FileAttributes.ReparsePoint)!=0 ||
           File.Exists(path)&&(File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0)
            throw new InvalidDataException("Discord settings cannot use links.");
        return path;
    }
    private static void Validate(Account a){
        var s=a.settings;
        if(s.templates!=null&&s.templates.Any(pair=>!KnownReply(pair.Key)||string.IsNullOrWhiteSpace(pair.Value)||pair.Value.Length>2000||
            pair.Value.Any(c=>char.IsControl(c)&&c!='\n'&&c!='\r'&&c!='\t')))
            throw new InvalidDataException("Use a known ECC reply and 1–2000 printable characters.");
        var routes=Routes(s);
        if(s.webhookName is null||s.webhookName.Length>100||s.webhookName.Any(char.IsControl))
            throw new InvalidDataException("Use a webhook channel name of up to 100 characters.");
        if(!string.IsNullOrEmpty(a.webhook)&&!Regex.IsMatch(a.webhook,@"\Ahttps://discord\.com/api/webhooks/[0-9]{15,20}/[A-Za-z0-9._-]{16,256}\z"))
            throw new InvalidDataException("Enter a standard HTTPS Discord webhook URL.");
        bool outputOnly=s.channelId==""&&a.token==""&&!s.commandsEnabled&&routes.Length==1;
        if(routes.Length>8||!routes.Any(r=>r.id==s.channelId)||routes.Select(r=>r.id).Distinct().Count()!=routes.Length||
            routes.Any(r=>!outputOnly&&!Snowflake.IsMatch(r.id)||r.name.Length>64||r.name.Any(char.IsControl)||
                r.prefixes?.Any(key=>!Prefix.IsMatch(key))==true))
            throw new InvalidDataException("Choose up to eight distinct Discord channels, including the primary channel.");
        if(!string.IsNullOrEmpty(s.aiModel)&&(!Regex.IsMatch(s.aiModel,@"\A[A-Za-z0-9_][A-Za-z0-9_.:/-]{0,127}\z")||
           s.aiModel.Contains("cloud",StringComparison.OrdinalIgnoreCase))||s.aiInstructions?.Length>1200)
            throw new InvalidDataException("Choose a local Ollama model and keep AI instructions under 1,201 characters.");
        if(!outputOnly&&!Snowflake.IsMatch(s.channelId)||!Regex.IsMatch(s.commandPrefix,@"\A[!?.$+/#~%&*:\-]{1,4}\z"))
            throw new InvalidDataException("Check the Discord channel ID and command prefix.");
        if(a.token.Length!=0&&!Regex.IsMatch(a.token,@"\A[A-Za-z0-9._-]{16,512}\z"))
            throw new InvalidDataException("Enter the raw bot token without spaces or the Bot prefix.");
        if(s.allowedUsers.Length>256||s.allowedUsers.Any(x=>!Snowflake.IsMatch(x))||
           s.prefixes.Length>256||s.prefixes.Any(x=>!Prefix.IsMatch(x)||!a.revisions.TryGetValue(x,out var r)||!Regex.IsMatch(r,@"\A[A-F0-9]{64}\z"))||
           s.allowedCommands.Any(x=>!Commands.Contains(x))||
           s.commandsEnabled&&(s.allowedUsers.Length==0||s.prefixes.Length>0&&s.allowedCommands.Length==0))
            throw new InvalidDataException("Choose allowed users, commands and saved profiles before enabling commands.");
        if(s.replies is null||s.replies.Length>MaxReplyRules)
            throw new InvalidDataException("Keep at most 1,000 custom replies.");
        var ids=new HashSet<Guid>();
        foreach(var rule in s.replies){
            if(rule==null||!Guid.TryParse(rule.id,out var id)||!ids.Add(id))
                throw new InvalidDataException("Each custom reply needs a unique valid ID.");
            if(rule.match is not ("exact" or "contains")||
               !string.IsNullOrEmpty(rule.channelId)&&!routes.Any(c=>c.id==rule.channelId)||
               string.IsNullOrWhiteSpace(rule.trigger)||rule.trigger.Length>120||
               rule.response is null||string.IsNullOrWhiteSpace(rule.response)&&(rule.embed==null||rule.ai)||
               rule.response.Length>1800||rule.cooldown is <1 or >86400)
                throw new InvalidDataException("Check reply channels, triggers, responses and cooldowns.");
            if(rule.category is null||rule.category.Length>64||rule.category.Any(char.IsControl)||
               rule.roleIds is {} roles&&(roles.Length>32||roles.Any(x=>x==null||!Snowflake.IsMatch(x))||roles.Distinct().Count()!=roles.Length))
                throw new InvalidDataException("Use a category up to 64 characters and up to 32 distinct Discord role IDs.");
            ValidateEmbed(rule.embed);
        }
    }
    private static void AccountStorage(bool save,Action action){
        long start=Stopwatch.GetTimestamp();
        const string area="Discord settings";
        DesktopTrace.Log("DEBUG",area,save?"Validating Discord permissions and protecting local settings.":"Checking saved Discord settings for this Windows account.");
        try{
            action();
            DesktopTrace.Log("CONTEXT",area,save?"Verified and saved the protected Discord settings.":"Discord settings are ready. Defaults apply when no file exists.");
        }catch(Exception ex){
            DesktopTrace.Log("ERROR",area,(save?"Discord settings write failed (":"Discord settings read failed (")+ex.GetType().Name+"). Review folder permissions and the Windows account.");
            throw;
        }finally{
            DesktopTrace.Log("PERF",area,save?"Protecting and saving local settings":"Loading local settings",Stopwatch.GetElapsedTime(start).TotalMilliseconds);
        }
    }
    private void Load(){
        if(!loaded)AccountStorage(false,ReadAccount);
    }
    private void ReadAccount(){
        var path=ConfigFile();
        if(File.Exists(path)){
            if(new FileInfo(path).Length>MaxSettingsBytes)throw new InvalidDataException("Discord settings exceed the local size limit.");
            var bytes=ProtectedData.Unprotect(File.ReadAllBytes(path),null,DataProtectionScope.CurrentUser);
            try{
                var saved=JsonSerializer.Deserialize<Account>(bytes)??throw new JsonException();
                Validate(saved);
                account=saved;
            }finally{CryptographicOperations.ZeroMemory(bytes);}
        }else{
            try{ImportClassic(true);}
            catch(Exception ex) when(ex is JsonException or InvalidDataException or Notice or IOException or UnauthorizedAccessException or CryptographicException){
                status="Classic Discord import incomplete. Review Bot Settings before connecting.";
                DesktopTrace.Log("ERROR","Discord settings","Automatic migration skipped ("+ex.GetType().Name+"). Review Classic settings and local write permissions. Original settings retained.");
                if(File.Exists(path))throw;
            }
        }
        loaded=true;
    }
    private Settings SaveReplyRules(JsonElement input){
        if(input.EnumerateObject().Any(p=>p.Name is not ("op" or "replyRules" or "settings" or "revisions" or "expectedRevision")))
            throw new InvalidDataException("Save reply rules separately from credentials and permissions.");
        var draft=input.GetProperty("settings").Deserialize<Settings>()??throw new JsonException();
        var updated=account.settings with {replies=draft.replies,templates=draft.templates};
        if(JsonSerializer.Serialize(updated with {replies=[],templates=null})!=JsonSerializer.Serialize(draft with {replies=[],templates=null}))
            throw new InvalidDataException("Only automated replies can change here. Reload Discord settings and try again.");
        // Ignore revisions sent by the shared Save bridge. Editing a reply never
        // approves a newer game profile or replaces the active command catalog.
        var catalog=(commandSettings??account.settings) with {replies=updated.replies,templates=updated.templates};
        AccountStorage(true,()=>WriteAccount(account with {settings=updated},keepChat:true));
        return catalog;
    }
    // Called under the same gate as Poll. Build the next policy before committing
    // so a bad profile cannot leave the worker using stale authorization.
    private Settings SaveCommandPermissions(JsonElement input){
        if(input.EnumerateObject().Any(p=>p.Name is not ("op" or "commandPermissions" or "settings" or "revisions" or "expectedRevision")))
            throw new InvalidDataException("Save credentials separately in Bot Settings.");
        var draft=input.GetProperty("settings").Deserialize<Settings>()??throw new JsonException();
        var saved=account.settings;
        var routes=Routes(saved);
        var updated=Routes(draft);
        if(updated.Length!=routes.Length)throw new InvalidDataException("Channel list changed. Review Bot Settings.");
        var policy=saved with {
            commandsEnabled=draft.commandsEnabled,allowedUsers=draft.allowedUsers,
            allowedCommands=draft.allowedCommands,prefixes=draft.prefixes,
            channels=routes.Select((r,i)=>r with {commands=updated[i].commands}).ToArray()
        };
        if(JsonSerializer.Serialize(policy)!=JsonSerializer.Serialize(draft with {channels=updated}))
            throw new InvalidDataException("Only command permissions can change here. Reload Discord settings and try again.");
        var revisions=new Dictionary<string,string>(account.revisions);
        foreach(var key in policy.prefixes){
            if(!input.GetProperty("revisions").TryGetProperty(key,out var hash))
                throw new InvalidDataException("Reload and review the selected profiles.");
            revisions[key]=hash.GetString()!;
        }
        var next=account with {settings=policy,revisions=revisions};
        Validate(next);
        var catalog=CommandCatalog(next);
        AccountStorage(true,()=>WriteAccount(next,keepChat:true));
        return catalog;
    }
    private Account PrepareSettings(JsonElement input){
        var settings=input.GetProperty("settings").Deserialize<Settings>()??throw new JsonException();
        string token=input.TryGetProperty("clearToken",out var clear)&&clear.ValueKind==JsonValueKind.True?"":account.token;
        if(input.TryGetProperty("token",out var value)&&value.GetString() is {Length:>0} supplied)token=supplied.Trim();
        var hook=input.TryGetProperty("clearWebhook",out var remove)&&remove.ValueKind==JsonValueKind.True?"":account.webhook;
        if(input.TryGetProperty("webhook",out var url)&&url.GetString() is {Length:>0} suppliedUrl)hook=suppliedUrl.Trim();
        bool broadcast=!string.IsNullOrEmpty(hook)&&(input.TryGetProperty("webhookNotices",out var flag)?flag.GetBoolean():account.webhookNotices);
        var revisions=new Dictionary<string,string>();
        var notices=Routes(settings).Where(r=>r.notices).ToArray();
        var keys=settings.prefixes.AsEnumerable();
        if(broadcast||notices.Length>0)keys=keys.Concat(input.GetProperty("revisions").EnumerateObject()
            .Where(p=>broadcast||notices.Any(r=>Applies(r,p.Name))).Select(p=>p.Name));
        foreach(var key in keys.Distinct()){
            if(!input.GetProperty("revisions").TryGetProperty(key,out var hash))throw new InvalidDataException("Reload and review the selected profiles.");
            revisions.Add(key,hash.GetString()!);
        }
        var next=new Account(settings with {available=null,aliases=null,webhookName=hook.Length==0?"":settings.webhookName,
            connectOnStartup=settings.connectOnStartup&&token.Length>0,
            webhookFallback=settings.webhookFallback&&!broadcast&&hook.Length>0&&token.Length>0},token,revisions,hook,broadcast);
        Validate(next);
        return next;
    }
    internal async Task<string> ChangeIdentity(string key,string? next,string action,int requestId,Func<Task<string>> execute){
        string Refuse(string error){
            DesktopTrace.Log("WARN","Profiles",error);
            return JsonSerializer.Serialize(new{requestId,ok=false,error});
        }
        if(!await gate.WaitAsync(5000,shutdown))return Refuse("Discord is busy. Retry shortly.");
        try{
            await Task.Run(Load,shutdown);
            var before=account;
            var settings=before.settings;
            bool Used(string id)=>settings.prefixes.Contains(id)||Routes(settings).Any(r=>r.prefixes?.Contains(id)==true);
            if(action=="Remove"&&Used(key))return Refuse("Remove this profile from Discord command and channel assignments first.");
            if(next==null)return await execute();
            if(!System.Text.RegularExpressions.Regex.IsMatch(next,@"\A[A-Z0-9]{1,12}\z")||Used(next)||before.revisions.ContainsKey(next))
                return Refuse("Choose an unused prefix outside existing Discord assignments.");
            if(!Used(key)&&!before.revisions.ContainsKey(key))return await execute();
            if(connected)return Refuse("Disconnect Discord before changing this assigned prefix.");
            string[] Map(string[] keys)=>keys.Select(x=>x==key?next:x).ToArray();
            var revised=settings with {prefixes=Map(settings.prefixes),channels=settings.channels?.Select(r=>r with {prefixes=r.prefixes==null?null:Map(r.prefixes)}).ToArray()};
            // Retain the prior approval hash. Commands require a fresh review after a profile change.
            var hashes=new Dictionary<string,string>(before.revisions);
            if(hashes.Remove(key,out var hash))hashes.Add(next,hash);
            await Task.Run(()=>Persist(before with {settings=revised,revisions=hashes}),shutdown);
            bool committed=false;
            try{
                var reply=await execute();
                using var result=JsonDocument.Parse(reply);
                committed=result.RootElement.GetProperty("ok").GetBoolean();
                return reply;
            }finally{
                if(!committed)await Task.Run(()=>Persist(before));
                DesktopTrace.Log("CONTEXT","Profiles",committed?"Discord assignments moved. Review the new profile revision before sending commands.":"Restored Discord assignments after a rejected rename.");
            }
        }finally{gate.Release();}
    }
    private void Persist(Account next)=>AccountStorage(true,()=>WriteAccount(next));
    private void WriteAccount(Account next,bool createOnly=false,bool keepChat=false){
        var (temp,path)=StageAccount(next);
        try{CommitAccount(next,temp,path,createOnly,keepChat);}
        finally{if(File.Exists(temp))File.Delete(temp);}
    }
    private void CommitAccount(Account next,string temp,string path,bool createOnly=false,bool keepChat=false){
        StorageInventory.CheckOwnership(dataRoot);
        File.Move(temp,path,!createOnly);
        account=next;
        settingsRevision=Guid.NewGuid().ToString("N");
        if(!keepChat)messages.Clear();
    }
    private (string temp,string path) StageAccount(Account next){
        Validate(next);
        StorageInventory.CheckOwnership(dataRoot);
        var path=ConfigFile();
        var temp=path+"."+Guid.NewGuid().ToString("N")+".tmp";
        var plain=JsonSerializer.SerializeToUtf8Bytes(next);
        try{
            if(plain.Length>MaxSettingsBytes)throw new InvalidDataException("Reduce the size of saved replies and media to fit the 64 MiB limit.");
            var encrypted=ProtectedData.Protect(plain,null,DataProtectionScope.CurrentUser);
            if(encrypted.Length>MaxSettingsBytes)throw new InvalidDataException("Protected Discord settings exceed 64 MiB. Reduce reply or media sizes.");
            File.WriteAllBytes(temp,encrypted);
            var verify=ProtectedData.Unprotect(File.ReadAllBytes(temp),null,DataProtectionScope.CurrentUser);
            try{
                if(!CryptographicOperations.FixedTimeEquals(plain,verify))throw new IOException();
            }finally{CryptographicOperations.ZeroMemory(verify);}
            return (temp,path);
        }catch{
            if(File.Exists(temp))File.Delete(temp);
            throw;
        }finally{CryptographicOperations.ZeroMemory(plain);}
    }
}
