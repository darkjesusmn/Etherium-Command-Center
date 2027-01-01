namespace Ecc.Desktop;

// Classification is descriptive. A path match cannot prove integrity, availability
// of a replacement, or permission to remove a file.
internal static class StoragePolicy
{
    internal sealed record Rule(string Id,string Label,string Owner,string Retention,string Recovery,bool Replaceable=false);

    internal static IReadOnlyList<Rule> Rules {get;} = Array.AsReadOnly<Rule>([
        new("runtime","Managed application","ECC updater","Keep the installed version","Verified release package or full rollback"),
        new("support","Launchers, tools and Classic modules","ECC installation owner","Keep support files and any local edits outside the managed update list","Original portable package or a verified backup of this installation"),
        new("prerequisites","Portable prerequisites","ECC launcher","Keep installed components and offline sources","Launcher repair using verified packages"),
        new("cache","Prerequisite package cache","ECC launcher","Keep for offline repair until replacement is verified","Download the pinned package and verify its manifest hash",true),
        new("artwork","Optional artwork","Image library","Preserve custom and offline images","Original assets or a verified library backup"),
        new("catalogs","Item and vehicle catalogs","Game tools","Keep local selections and installed catalogs","Matching catalog source or saved copy"),
        new("profiles","Server profiles","Server owner","Keep identities and private settings","Restore the original profile and linked data"),
        new("worlds","Worlds and saves","Game server","Keep all player progress","Restore a consistent game backup with the server stopped"),
        new("credentials","Accounts and credentials","Account owner","Protect keys and machine-bound data","Use the original Windows account or reauthorize"),
        new("mods","Mods and packs","Server owner","Keep installed versions and local edits","Restore the matching mod set and configuration"),
        new("transactions","Operations and staging","ECC workers","Protect pending work and recovery state","Use the owning operation to resume or recover"),
        new("settings","Settings and local state","ECC owner","Keep private configuration","Restore a protected configuration backup"),
        new("recordings","Desktop recordings","Desktop diagnostics","Keep active and archived sessions until reviewed","Original segments or verified private history export"),
        new("journal","Desktop logs and transcripts","Desktop diagnostics","Keep active logs and review inactive history","Original logs or verified private history export"),
        new("classic","Classic and other logs","Original logger","Preserve logs and Classic REC archives","Original files or protected backup"),
        new("backups","Backups and mod history","Server owner","Keep until recovery is independently verified","Preserve original backup sets and history"),
        new("rollback","Update rollback copies","ECC updater","Keep ECC recovery files until verified","Use ECC recovery with the matching verified backup"),
        new("staging","Update staging","ECC updater","Protect downloads and pending handoffs","Resume through ECC update or recovery"),
        new("exports","Private exports","ECC owner","Keep verified reports and history archives","Preserve originals and independent copies"),
        new("browser","WebView user data","Desktop client","Protect sessions and local preferences","Original user data or sign in again"),
        new("developer","Development files and evidence","Developer","Retain sources, fixtures and review receipts","Source repository and independent evidence backups"),
        new("unknown","Unclassified files","Unconfirmed","Preserve until ownership is established","Confirm the original source and backup before changes")
    ]);
    private static readonly Dictionary<string,Rule> ById=Rules.ToDictionary(rule=>rule.Id);
    private static readonly HashSet<string> Support=new(StringComparer.OrdinalIgnoreCase){
        "Start ECC Preview.exe","Desktop/Start ECC Preview.exe","Desktop/Start Minecraft Preview.cmd",
        "Recover ECC.cmd","Start.bat","Launch.vbs","Launch.ps1","Check CPU Sensors.bat",
        "Launcher shortcut.txt","Etherium Command Center.lnk","Etherium Command Center Preview.lnk",
        "Check Profile Drive Capture.bat","Create ECC shortcut.bat","Desktop/Read-RecordingSession.ps1",
        "Desktop/Host/bin/Portable/Microsoft.Web.WebView2.Core.xml",
        "Desktop/Host/bin/Portable/Microsoft.Web.WebView2.WinForms.xml",
        "Desktop/Host/Ecc.UpdateFiles.txt","Desktop/Host/Ecc.UpdatePublicKey.pem","README.md"
    };

    // Exact download destinations from Requirements/Windows-x64.json. Other versions
    // stay protected by default. Downloads also holds live game installation work.
    private static readonly HashSet<string> Packages=new(StringComparer.OrdinalIgnoreCase){
        "Requirements/Downloads/aspnetcore-runtime-10.0.16-win-x64.zip",
        "Requirements/Downloads/windowsdesktop-runtime-10.0.16-win-x64.zip",
        "Requirements/Downloads/microsoft.web.webview2.1.0.4402.50.nupkg",
        "Requirements/Downloads/Microsoft.WebView2.FixedVersionRuntime.159.0.4402.78.x64.cab"
    };

    // Shared by portable game installs and the separately measured profile roots.
    // Folder names describe ownership only. They never authorize cleanup.
    internal static string? GameFolder(string name,string parent)=>name.ToLowerInvariant() switch{
        "world" or "worlds" or "worlds_local" or "saves" or "savegames" or "savedarks" or
        "world_nether" or "world_the_end"=>"worlds",
        "mods" or "mods_disabled" or "modpacks" or "plugins" or "ecc-disabled-mods" or
        "behavior_packs" or "resource_packs" or "resourcepacks" or "ecc-serverpacks"=>"mods",
        "~mods" or "logicmods" when parent.Equals("Paks",StringComparison.OrdinalIgnoreCase)=>"mods",
        "content" when parent.Equals("Workshop",StringComparison.OrdinalIgnoreCase)=>"mods",
        "ecc-local-mods"=>"mods",
        _ when name.StartsWith(".ecc-server-update-",StringComparison.OrdinalIgnoreCase)=>"transactions",
        _=>null
    };

    internal static Rule Classify(string relative,bool managed)
    {
        const StringComparison comparison=StringComparison.OrdinalIgnoreCase;
        bool Under(string prefix)=>relative.StartsWith(prefix,comparison);
        bool Ends(string suffix)=>relative.EndsWith(suffix,comparison);
        if(managed)return ById["runtime"];
        // Classify by the enclosing protected tree before inspecting names inside
        // a snapshot, browser profile, fixture or staged release.
        if(Under("Backups/EccUpdates/"))return ById["rollback"];
        if(Under("Backups/"))return ById["backups"];
        if(Under("Requirements/Updates/"))return ById["staging"];
        if(Under("Requirements/Temp/"))return ById["transactions"];
        if(Under("Requirements/Hytale/")){
            if(Ends("/.hytale-downloader-credentials.json"))return ById["credentials"];
            if(Ends("/hytale-downloader-windows-amd64.exe"))return ById["support"];
            if(Ends("/mod_notes.json")||Ends("/cf_mod_metadata.json"))return ById["mods"];
            return ById["settings"];
        }
        if(Under("Requirements/GameWork/Launchers/"))return ById["support"];
        if(Under("Requirements/GameWork/DisabledMods/"))return ById["mods"];
        if(Under("Requirements/GameWork/RemovedMods/")||
           Under("Requirements/GameWork/LocalMods/")&&relative.Contains("/Disabled/",comparison))return ById["mods"];
        if(Under("Requirements/GameWork/")||Under("Requirements/Staging/")||Under("Requirements/Downloads/ModStaging/")||
           Under("Requirements/Downloads/SPT/"))return ById["transactions"];
        if(Under("Requirements/"))return ById[Packages.Contains(relative)?"cache":"prerequisites"];
        // The portable sensor bundle includes its installer, dependencies
        // and required license notices. None are disposable download cache.
        if(Under("Modules/HardwareSensors/"))return ById["prerequisites"];
        if(Under("Logs/Desktop/Recordings/")||Under("Logs/Desktop/RecordingArchive/"))return ById["recordings"];
        if(Under("Logs/Desktop/"))return ById["journal"];
        if(Under("Logs/"))return ById["classic"];
        if(Under("Exports/"))return ById["exports"];
        if(Under("Desktop/Host/Data/"))return ById["browser"];
        if(Under("Config/AssetCache/")||Under("Packaging/CatalogAssets/"))
            return ById[Ends(".json")||Ends(".txt")?"catalogs":"artwork"];
        if(Under("Config/")){
            if(Ends(".dat")||Ends(".pfx")||Ends(".key")||Ends("/LanAccounts.json")||Ends("/LanEndpoint.json"))
                return ById["credentials"];
            if(Ends("/DesktopOperations.json")||Ends("/DesktopMaintenance.json")||Ends(".tmp"))return ById["transactions"];
            if(Ends("Catalog.json"))return ById["catalogs"];
            if(Under("Config/Branding/"))return ById["artwork"];
            return ById["settings"];
        }
        if(Under("ECC-Signing/"))return ById["credentials"];
        if(Under("Servers/")||Under("Games/")){
            var parts=relative.Split('/');
            // Older releases kept snapshots next to disabled originals.
            if(parts.Length>6&&parts[2].Equals("ECC-Local-Mods",comparison)&&parts[5].Equals("snapshot",comparison))return ById["backups"];
            // Skip the container and installation name, which can be arbitrary.
            for(int i=2;i<parts.Length-1;i++)
                if(GameFolder(parts[i],parts[i-1]) is {} kind)return ById[kind];
        }
        if(Under("Profiles/")||Under("Profiles-")&&Ends(".json"))return ById["profiles"];
        if(Under("Docs/")||Under("Packaging/")||Under("ECC-Review/")||Under("ECC-Git/")||
           Under("NexusPreview/")||Under("Desktop/Phase")||Under("Desktop/ClassicContracts")||
           Under("Desktop/Browser17Pins.")||Under("Desktop/Ecc.Version.")||
           Under("Desktop/PreviewLauncher.")||Under("Desktop/StartingEcc.")||
           Under("Tools/Test")||Under("Tools/")&&(Ends("Fixture.cs")||Ends("Fixture.ps1")||Ends(".cjs")||Ends(".py"))||
           Under("Tools/__pycache__/SummarizeEccLogEvidence.")&&Ends(".pyc")||
           Under("Desktop/Test-")||Under("Desktop/Host/obj/")||Under("Desktop/Host/bin/Debug/")||
           Under("Desktop/Host/")&&(Ends(".cs")||Ends(".csproj")))return ById["developer"];
        if(Support.Contains(relative)||Under("Notices/")||
           (Under("Modules/")||Under("Tools/"))&&(Ends(".ps1")||Ends(".psm1")||Ends(".cs")))
            return ById["support"];
        if(Under("Worlds/")||Under("World/")||Under("Saves/"))return ById["worlds"];
        if(Under("Mods/")||Under("Modpacks/"))return ById["mods"];
        return ById["unknown"];
    }
}
