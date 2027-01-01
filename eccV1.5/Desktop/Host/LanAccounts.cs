using System.Diagnostics;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace Ecc.Desktop;

internal sealed class LanAccountException(string message):Exception(message);

internal sealed record LanGrant(string Username,string Role,string[] Profiles,string Device)
{
    internal static string[] Preset(string role)=>role switch {
        "Owner" or "Administrator" or "Operator"=>["status","logs","start","stop","restart"],
        "Observer" or "Moderator"=>["status","logs"],
        _=>[]
    };
    internal string[] Actions {get;init;}=Preset(Role);
    // Keep existing accounts and newly selected roles on the original defaults.
    internal static string[] Optional(string role)=>role switch{
        "Administrator" or "Operator"=>["players","chat","commands","config","verify"],
        "Moderator"=>["players","chat"],
        _=>[]
    };
    internal bool CanUse(string tool,string prefix)=>Role=="Owner"||Allows("status",prefix)&&Allows(tool,prefix);
    internal Dictionary<string,string[]> Overrides {get;init;}=new(StringComparer.OrdinalIgnoreCase);
    internal bool CanManage {get;init;}=Role=="Owner";
    internal bool Ecc=>Role!="Viewer";
    internal string Avatar {get;init;}="user";
    internal string Theme {get;init;}="ECC Original";
    internal bool Compact {get;init;}
    internal bool Tv {get;init;}=Role=="Viewer";
    internal bool Allows(string action,string prefix)=>
        Actions.Contains(action)&&(Role=="Owner"||Profiles.Contains(prefix,StringComparer.OrdinalIgnoreCase)&&
            (!Overrides.TryGetValue(prefix,out var allowed)||allowed.Contains(action)));
}

// One instance per host, shared across listener lifetimes.
internal sealed class LanAccounts(string root)
{
    private const string Area="LAN accounts";
    private readonly object gate=new();
    private readonly string file=Path.Combine(root,"Config","LanAccounts.json");
    private sealed record Session(string Id,string Name,DateTimeOffset Expires,string Digest,bool Remember);
    private sealed record Policy(string role,string[] profiles,string[] actions,string avatar="user",string theme="ECC Original",
        bool compact=false,bool tv=false,string[] libraries=null!,bool manageUsers=false)
    {
        public Dictionary<string,string[]> overrides {get;init;}=[];
        internal string[] For(string profile)=>overrides.GetValueOrDefault(profile,actions);
    }
    private static Policy Preset(string role,string[] profiles)=>new(role,profiles,LanGrant.Preset(role),libraries:[],tv:role=="Viewer",manageUsers:role=="Owner");
    // Preserve the original array format. The first row carries the global defaults across atomic writes.
    private sealed record Account(string Username,string Role,string[] Profiles,bool Disabled,byte[] Salt,byte[] Hash,Session[] Devices,
        Policy? Access=null,Policy? Defaults=null,string? JournalId=null)
    {
        // Existing stores need no migration. Preserve this opaque identity on
        // password reset, and never include it in a grant or account view.
        internal string Reader {get;}=JournalId??Convert.ToHexString(SHA256.HashData(Salt));
        internal Policy Effective()=>Access??Preset(Role,Profiles);
        internal LanGrant Grant(string id){
            var p=Effective();
            return new(Username,Role,Profiles.ToArray(),id){Actions=p.actions.ToArray(),CanManage=p.manageUsers,
                Overrides=p.overrides.ToDictionary(k=>k.Key,k=>k.Value.ToArray(),StringComparer.OrdinalIgnoreCase),
                Avatar=p.avatar,Theme=p.theme,Compact=p.compact,Tv=p.tv};
        }
    }
    private Policy Defaults=>Accounts.FirstOrDefault()?.Defaults??Preset("Observer",[]);
    private static bool ValidActions(string[] actions,string[] maximum)=>actions.All(maximum.Contains)&&
        (actions.Contains("status")||actions.All(a=>a=="logs"));
    private static bool Valid(Policy p)=>ValidRole(p.role)&&p.profiles.All(ValidProfile)&&
        ValidActions(p.actions,[..LanGrant.Preset(p.role),..LanGrant.Optional(p.role)])&&
        p.overrides.All(k=>p.role!="Owner"&&p.profiles.Contains(k.Key)&&ValidActions(k.Value,p.actions))&&
        p.avatar.Length is >0 and <=32&&p.avatar.All(c=>char.IsAsciiLetterOrDigit(c)||c is '-' or '_')&&
        p.theme is ("system" or "light" or "dark" or "ECC Original" or "Neon Black" or "Inferno" or "Discord" or "TeamSpeak" or "Mumble" or "Codex Dark")&&
        p.libraries.All(ValidName)&&(p.tv||p.libraries.Length==0)&&
        (p.role!="Viewer"||p.tv&&p.profiles.Length==0)&&
        (p.role=="Owner"?p.manageUsers&&LanGrant.Preset("Owner").All(p.actions.Contains):!p.manageUsers||p.role=="Administrator");
    private static bool Within(Policy actor,Policy target)=>actor.role=="Owner"||
        (actor.manageUsers&&target.role is not ("Owner" or "Administrator")&&
        target.profiles.All(id=>actor.profiles.Contains(id)&&target.For(id).All(actor.For(id).Contains))&&
        target.actions.All(actor.actions.Contains)&&
        (!target.tv||actor.tv&&target.libraries.All(actor.libraries.Contains)));
    private volatile Account[]? state;
    private long generation;
    private static bool Owner(Account a)=>a.Role=="Owner"&&!a.Disabled;
    private static bool Same(string a,string b)=>string.Equals(a,b,StringComparison.OrdinalIgnoreCase);
    private static bool Active(Session s)=>s.Expires>DateTimeOffset.UtcNow;
    private static bool ValidRole(string role)=>role is "Owner" or "Administrator" or "Operator" or "Moderator" or "Observer" or "Viewer";
    private static bool ValidProfile(string id)=>id.Length is >0 and <=32 && id.All(c=>char.IsAsciiLetterUpper(c)||char.IsAsciiDigit(c)||c is '_' or '-');
    private static bool ValidName(string name)=>name!=null&&name.Length is >0 and <=48 && name.All(c=>char.IsAsciiLetterOrDigit(c)||c is '.' or '-' or '_');
    private static byte[] Derive(string password,byte[] salt)=>Rfc2898DeriveBytes.Pbkdf2(password,salt,600000,HashAlgorithmName.SHA256,32);
    private static string Digest(string token)=>Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(token)));

    private void CheckAccountPath()
    {
        for(string? part=Path.GetFullPath(file);part!=null;part=Path.GetDirectoryName(part)){
            try{
                if((File.GetAttributes(part)&FileAttributes.ReparsePoint)!=0)
                    throw new IOException("Linked LAN account storage is unavailable.");
            }catch(FileNotFoundException){}catch(DirectoryNotFoundException){}
        }
    }

    private Account[] Accounts
    {
        get{
            if(state!=null)return state;
            try{
                CheckAccountPath();
                var rows=JsonSerializer.Deserialize<Account[]>(File.ReadAllBytes(file));
                if(rows==null||!rows.Any(Owner)||rows.Select(a=>a.Username).Distinct(StringComparer.OrdinalIgnoreCase).Count()!=rows.Length||
                    rows.Any(a=>!ValidName(a.Username)||!ValidRole(a.Role)||!a.Profiles.All(ValidProfile)||
                    a.JournalId is {} key&&(key.Length!=64||key.Any(c=>!char.IsAsciiHexDigitUpper(c)))||
                    !Valid(a.Effective())||a.Effective().role!=a.Role||!a.Effective().profiles.SequenceEqual(a.Profiles)||
                    (a.Defaults!=null&&(!Valid(a.Defaults)||a.Defaults.role=="Owner"))||a.Salt.Length!=16||a.Hash.Length!=32||a.Devices.Any(d=>!d.Remember||d.Digest.Length!=64))||
                    rows.Select(a=>a.Reader).Distinct(StringComparer.Ordinal).Count()!=rows.Length)
                    throw new LanAccountException("Invalid LAN account store.");
                return state=rows;
            }catch(FileNotFoundException){return state=[];}
            catch(DirectoryNotFoundException){return state=[];}
            catch(Exception e){
                DesktopTrace.Log("ERROR",Area,"Unable to read accounts ("+e.GetType().Name+").");
                throw new LanAccountException("Cannot read LAN accounts. Check the local account file.");
            }
        }
    }
    internal bool HasOwner {get{lock(gate)return Accounts.Any(Owner);}}

    private void Commit(Account[] next)
    {
        var temp=file+"."+Guid.NewGuid().ToString("N")+".tmp";
        bool created=false;
        try{
            StorageInventory.CheckOwnership(root);
            CheckAccountPath();
            Directory.CreateDirectory(Path.GetDirectoryName(file)!);
            CheckAccountPath();
            var persisted=next.Select(a=>a with {Devices=a.Devices.Where(s=>s.Remember&&Active(s)).ToArray()});
            using(var stream=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
                created=true;
                JsonSerializer.Serialize(stream,persisted);
                stream.Flush(true);
            }
            StorageInventory.CheckOwnership(root);
            CheckAccountPath();
            File.Move(temp,file,overwrite:Accounts.Length>0);
            state=next;
        }catch(Exception e){
            DesktopTrace.Log("ERROR",Area,"Unable to save accounts ("+e.GetType().Name+").");
            if(created)try{CheckAccountPath();File.Delete(temp);}catch(IOException){}catch(UnauthorizedAccessException){}
            throw new LanAccountException("Cannot save LAN accounts. Check the local Config folder.");
        }
    }

    private static object View(Account[] rows,Policy defaults,Policy actor,string name)=>new {
        actor=name,isOwner=actor.role=="Owner",hasOwner=rows.Any(Owner),canSetDefaults=Within(actor,defaults),
        actorActions=actor.actions,actorOverrides=actor.overrides,actorTv=actor.tv,actorLibraries=actor.libraries,
        defaults=Within(actor,defaults)?defaults:null,
        users=rows.Where(a=>Within(actor,a.Effective())).Select(a=>{
            var p=a.Effective();
            return new {username=a.Username,p.role,p.profiles,p.actions,p.overrides,p.avatar,p.theme,p.compact,p.tv,p.libraries,p.manageUsers,
                disabled=a.Disabled,devices=a.Devices.Where(Active).Select(s=>new {id=s.Id,name=s.Name,expires=s.Expires,remember=s.Remember}).ToArray()};
        }).ToArray()
    };

    internal object Manage(JsonElement msg)=>Apply(null,msg);
    internal object ManageRemote(string token,JsonElement msg)=>Apply(token??"",msg);
    private object Apply(string? token,JsonElement msg){
        try{return Change(token,msg);}
        catch(Exception ex) when(ex is InvalidOperationException or KeyNotFoundException or JsonException or LanAccountException){
            DesktopTrace.Log("CONTEXT",Area,token==null?"Local account request denied.":"Remote account request denied.");
            if(ex is LanAccountException)throw;
            throw new LanAccountException("Invalid account request.");
        }
    }
    private object Change(string? token,JsonElement msg)
    {
        var start=Stopwatch.GetTimestamp();
        bool Has(string key)=>msg.TryGetProperty(key,out _);
        string Field(string key,string fallback="")=>msg.TryGetProperty(key,out var value)?value.GetString()??"":fallback;
        bool Flag(string key,bool fallback=false)=>msg.TryGetProperty(key,out var v)?v.GetBoolean():fallback;
        string[] Items(string key,string[] fallback)=>Has(key)?msg.GetProperty(key).EnumerateArray()
            .Select(v=>v.GetString()??"").Distinct(StringComparer.Ordinal).ToArray():fallback;
        var op=Field("op");
        var self=op is "Me" or "Preferences" or "Forget";
        Account? Actor(){
            if(token==null&&!self)return null;
            var grant=Resolve(token??"");
            if(grant==null||(!self&&!grant.CanManage))throw new LanAccountException("Access denied.");
            return Accounts.Single(a=>a.Username==grant.Username);
        }
        Policy UpdatePolicy(Policy p){
            var role=self?p.role:Field("role",p.role);
            var tv=self?p.tv:role=="Viewer"||Flag("tv",p.tv);
            var result=p with {
                role=role,avatar=Field("avatar",p.avatar),theme=Field("theme",p.theme),compact=Flag("compact",p.compact),
                profiles=self?p.profiles:role=="Viewer"?[]:Items("profiles",p.profiles).Select(v=>v.ToUpperInvariant()).Distinct().ToArray(),
                actions=self?p.actions:role=="Owner"?LanGrant.Preset(role):Items("actions",role==p.role?p.actions:LanGrant.Preset(role)),
                tv=tv,libraries=self?p.libraries:tv?Items("libraries",p.libraries):[],
                manageUsers=self?p.manageUsers:role=="Owner"||role=="Administrator"&&Flag("manageUsers",role==p.role&&p.manageUsers)
            };
            if(!self){
                Dictionary<string,string[]> reductions=[];
                if(Has("overrides")){
                    foreach(var item in msg.GetProperty("overrides").EnumerateObject()){
                        var allowed=item.Value.EnumerateArray().Select(v=>v.GetString()??"").Distinct().ToArray();
                        if(!reductions.TryAdd(item.Name.ToUpperInvariant(),allowed))
                            throw new LanAccountException("Duplicate server permissions.");
                    }
                }else if(role!="Owner"&&p.overrides.Count>0){
                    if(op=="Bulk"&&result.profiles.Except(p.profiles).Any())
                        throw new LanAccountException("Specify server permissions when expanding restricted assignments.");
                    foreach(var (id,allowed) in p.overrides)
                        if(result.profiles.Contains(id))reductions.Add(id,allowed.Intersect(result.actions).ToArray());
                }
                result=result with {overrides=reductions};
            }
            if(!Valid(result))throw new LanAccountException("Invalid account preferences or permissions.");
            return result;
        }
        if(!self&&op is not ("List" or "Defaults" or "Create" or "Edit" or "Bulk" or "Reset" or "Revoke" or "Remove"))
            throw new LanAccountException("Unknown account operation.");
        var names=self||op is "Defaults" or "List"?Array.Empty<string>():op=="Bulk"?Items("usernames",[]):[Field("username")];
        if(op=="Bulk"&&names.Length==0||!names.All(ValidName))throw new LanAccountException("Use 1–48 letters A–Z, digits, dot, dash or underscore for usernames.");
        var targets=names.ToHashSet(StringComparer.OrdinalIgnoreCase);
        byte[] salt=[],hash=[];
        if(op is "Create" or "Reset"){
            lock(gate)Actor();
            var password=Field("password");
            if(password.Length is <12 or >256||string.IsNullOrWhiteSpace(password))throw new LanAccountException("Use a password of 12–256 characters.");
            salt=RandomNumberGenerator.GetBytes(16);
            hash=Derive(password,salt);
            DesktopTrace.Log("PERF",Area,"Password derivation",Stopwatch.GetElapsedTime(start).TotalMilliseconds);
        }
        lock(gate){
            var sender=Actor();
            var actor=sender?.Effective()??Preset("Owner",[]);
            var name=sender?.Username??"";
            var device=token==null?"desktop":Resolve(token)?.Device??throw new LanAccountException("Access denied.");
            var rows=Accounts;
            var defaults=Defaults;
            if(self){
                var user=sender!;
                var p=user.Effective();
                if(op=="Preferences"){
                    p=UpdatePolicy(p);
                    user=user with {Access=p};
                }
                if(op=="Forget"){
                    var id=Field("device");
                    if(id==device||!user.Devices.Any(s=>s.Id==id&&Active(s)))throw new LanAccountException("Select another active device.");
                    user=user with {Devices=user.Devices.Where(s=>s.Id!=id).ToArray()};
                }
                if(op!="Me"){
                    Commit(rows.Select(a=>a==sender?user:a).ToArray());
                    generation++;
                    DesktopTrace.Log("CONTEXT",Area,$"{name} device {device} applied {op}.");
                }
                return new {p.avatar,p.theme,p.compact,devices=user.Devices.Where(Active).Select(s=>
                    new {id=s.Id,name=s.Name,expires=s.Expires,remember=s.Remember,current=s.Id==device}).ToArray()};
            }
            if(op=="List")return View(rows,defaults,actor,name);
            void Authorize(Policy target){
                if(!Within(actor,target)){
                    DesktopTrace.Log("CONTEXT",Area,$"{name} device {device} denied {op} outside scope.");
                    throw new LanAccountException("Outside your management permissions.");
                }
            }
            if(op=="Defaults"){
                Authorize(defaults);
                defaults=UpdatePolicy(defaults);
                if(defaults.role=="Owner")throw new LanAccountException("Owner cannot be a default role.");
                Authorize(defaults);
            }
            var hits=rows.Where(a=>targets.Contains(a.Username)).ToArray();
            if(op=="Create"){
                if(hits.Length!=0)throw new LanAccountException("That username is already in use.");
                rows=[..rows,new Account(names[0],defaults.role,defaults.profiles,false,salt,hash,[],defaults)];
            }else if(hits.Length!=targets.Count)throw new LanAccountException("Select existing users.");
            foreach(var hit in hits)Authorize(hit.Effective());
            Account Update(Account a){
                if(!targets.Contains(a.Username))return a;
                if(op=="Revoke"){
                    var id=Field("device");
                    if(id!=""&&!a.Devices.Any(s=>s.Id==id))throw new LanAccountException("Device no longer exists.");
                    return a with {Devices=a.Devices.Where(s=>id!=""&&s.Id!=id&&Active(s)).ToArray()};
                }
                if(op=="Reset")return a with {JournalId=a.Reader,Salt=salt,Hash=hash,Devices=[]};
                var p=UpdatePolicy(a.Effective());
                Authorize(p);
                return a with {Role=p.role,Profiles=p.profiles,Access=p,Disabled=Flag("disabled",a.Disabled),Devices=[]};
            }
            var next=op=="Remove"?rows.Where(a=>!targets.Contains(a.Username)).ToArray():rows.Select(Update).ToArray();
            if(!next.Any(Owner))throw new LanAccountException("At least one enabled Owner is required.");
            next[0]=next[0] with {Defaults=defaults};
            if(Flag("preview"))return View(next,defaults,actor,name);
            Commit(next);
            generation++;
            foreach(var target in targets.DefaultIfEmpty("defaults"))
                DesktopTrace.Log("CONTEXT",Area,$"{(name==""?"Local desktop":name)} device {device} applied {op} to {target}.");
            DesktopTrace.Log("PERF",Area,"Account change",Stopwatch.GetElapsedTime(start).TotalMilliseconds);
            return View(next,defaults,actor,name);
        }
    }

    internal string? Login(string username,string password,bool remember,string device)
    {
        if(!ValidName(username)||password.Length is <12 or >256)return null;
        var start=Stopwatch.GetTimestamp();
        Account? candidate;
        long epoch;
        lock(gate){
            epoch=generation;
            candidate=Accounts.FirstOrDefault(a=>Same(a.Username,username));
        }
        // Equal KDF cost for unknown users. Keep hashing outside the session lock.
        var hash=Derive(password,candidate?.Salt??new byte[16]);
        DesktopTrace.Log("PERF",Area,"Password verification",Stopwatch.GetElapsedTime(start).TotalMilliseconds);
        lock(gate){
            var current=Accounts.FirstOrDefault(a=>Same(a.Username,username));
            if(epoch!=generation||current==null||current.Disabled||candidate==null||current.Hash!=candidate.Hash||
               !CryptographicOperations.FixedTimeEquals(hash,current.Hash)){
                DesktopTrace.Log("CONTEXT",Area,"Sign-in denied.");
                return null;
            }
            var token=Convert.ToHexString(RandomNumberGenerator.GetBytes(32));
            var label=new string(device.Take(64).Where(c=>!char.IsControl(c)).ToArray()).Trim();
            var session=new Session(Guid.NewGuid().ToString("N"),label==""?"Browser":label,
                DateTimeOffset.UtcNow.AddHours(remember?720:12),Digest(token),remember);
            var devices=current.Devices.Where(Active).ToArray();
            if(devices.Length>=64)throw new LanAccountException("Revoke an existing device first.");
            var next=Accounts.Select(a=>a==current?a with {Devices=[..devices,session]}:a).ToArray();
            if(remember)Commit(next);else state=next;
            DesktopTrace.Log("CONTEXT",Area,$"Signed in {current.Username} device {session.Id}.");
            return token;
        }
    }

    internal LanGrant? Resolve(string token)
    {
        if(token is not {Length:64})return null;
        lock(gate)return Resolve(token,Accounts);
    }

    // The desktop relay must never wait on account file I/O. Its session has
    // already been resolved once. Re-read the latest published policy on each hop.
    internal LanGrant? ResolveCurrent(string token)=>state is {} snapshot?Resolve(token,snapshot):null;
    private static LanGrant? Resolve(string token,Account[] snapshot)
    {
        var digest=Digest(token);
        foreach(var account in snapshot){
            if(account.Disabled)continue;
            var session=account.Devices.FirstOrDefault(s=>s.Digest==digest&&Active(s));
            if(session!=null)return account.Grant(session.Id);
        }
        return null;
    }

    // UI dispatch must never wait for disk writes or password verification.
    internal bool ConfirmOwner(string token,LanGrant grant,string password)
    {
        if(password.Length is <12 or >256||!IsOwnerSession(token,grant))return false;
        var candidate=state?.FirstOrDefault(a=>Owner(a)&&a.Username==grant.Username);
        if(candidate==null)return false;
        var started=Stopwatch.GetTimestamp();
        var hash=Derive(password,candidate.Salt);
        try{
            return CryptographicOperations.FixedTimeEquals(hash,candidate.Hash)&&
                IsOwnerSession(token,grant)&&state!.Any(a=>a.Username==grant.Username&&a.Hash==candidate.Hash);
        }finally{
            CryptographicOperations.ZeroMemory(hash);
            DesktopTrace.Log("PERF",Area,"Owner confirmation",Stopwatch.GetElapsedTime(started).TotalMilliseconds);
        }
    }
    internal bool IsOwnerSession(string token,LanGrant grant)
    {
        if(token is not {Length:64}||state is not {} snapshot)return false;
        var digest=Digest(token);
        return snapshot.Any(a=>Owner(a)&&a.Username==grant.Username&&
            a.Devices.Any(s=>s.Id==grant.Device&&s.Digest==digest&&Active(s)));
    }

    internal string? JournalReader(string token,LanGrant grant)
    {
        if(token is not {Length:64}||grant.Role!="Owner"||!grant.Actions.Contains("logs")||state is not {} snapshot)return null;
        var digest=Digest(token);
        return snapshot.FirstOrDefault(a=>Owner(a)&&a.Username==grant.Username&&a.Effective().actions.Contains("logs")&&
            a.Devices.Any(s=>s.Id==grant.Device&&s.Digest==digest&&Active(s)))?.Reader;
    }

    internal bool StillAllowed(string token,string action,string prefix)
    {
        if(token is not {Length:64}||state is not {} snapshot)return false;
        var digest=Digest(token);
        foreach(var a in snapshot){
            if(!a.Disabled&&a.Devices.Any(s=>s.Digest==digest&&Active(s)))
                return a.Grant("").Allows(action,prefix);
        }
        return false;
    }

    internal void Logout(string token)
    {
        if(token is not {Length:64})return;
        var digest=Digest(token);
        lock(gate){
            foreach(var a in Accounts){
                var session=a.Devices.FirstOrDefault(s=>s.Digest==digest);
                if(session==null)continue;
                var next=Accounts.Select(row=>row==a?a with {Devices=a.Devices.Where(s=>s!=session).ToArray()}:row).ToArray();
                if(session.Remember)Commit(next);else state=next;
                DesktopTrace.Log("CONTEXT",Area,$"Signed out {a.Username} device {session.Id}.");
                return;
            }
        }
    }

    internal void Stop()
    {
        lock(gate){
            generation++;
            state=state?.Select(a=>a with {Devices=a.Devices.Where(s=>s.Remember&&Active(s)).ToArray()}).ToArray();
            DesktopTrace.Log("DEBUG",Area,"Temporary browser sessions cleared.");
        }
    }
}
