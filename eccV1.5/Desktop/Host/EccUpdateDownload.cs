using System.Net;
using System.Net.Http;
using System.Text.RegularExpressions;

namespace Ecc.Desktop;

internal static class EccUpdateDownload
{
    private const int ManifestLimit = 65536, SignatureLimit = 16 * 1024;
    internal const long MetadataLimit = ManifestLimit + SignatureLimit;
    internal sealed class CapacityException(string message) : IOException(message) { }
    internal interface IStagingProgress : IProgress<string>
    {
        void Verified(long archive,long expanded);
    }

    [System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
    private static extern bool GetDiskFreeSpaceEx(string directory, out long available, IntPtr total, IntPtr free);

    [System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode, SetLastError = true)]
    private static extern bool CreateDirectory(string path, IntPtr security);

    private static long AvailableBytes(string directory) =>
        GetDiskFreeSpaceEx(directory + Path.DirectorySeparatorChar, out var bytes, IntPtr.Zero, IntPtr.Zero)
            ? bytes : -1;
    private static readonly HttpClient Client = new(new HttpClientHandler
    {
        AllowAutoRedirect = false, UseCookies = false, UseDefaultCredentials = false
    }) { Timeout = Timeout.InfiniteTimeSpan };

    // Keep the selected archive locked while authenticating it. Never extract it here.
    internal static string VerifyOffline(string zip, string channel, CancellationToken token) =>
        CheckOffline(zip,channel,token,null,null);

    internal static void ImportOffline(string zip,string target,string channel,CancellationToken token,Func<string,long>? availableBytes=null) =>
        CheckOffline(zip,channel,token,target,availableBytes);

    private static string CheckOffline(string zip,string channel,CancellationToken token,string? target,Func<string,long>? availableBytes)
    {
        token.ThrowIfCancellationRequested();
        var path = Path.GetFullPath(zip);
        var match = Regex.Match(Path.GetFileName(path),
            @"\AECC-((?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}(?:-beta\.(?:0|[1-9][0-9]*))?)-win-x64\.zip\z");
        if (!match.Success || match.Groups[1].Length > 64 || path.StartsWith(@"\\") ||
            channel is not ("Stable" or "Beta") || new DriveInfo(Path.GetPathRoot(path)!).DriveType == DriveType.Network)
            throw new InvalidDataException("Choose a local ECC Windows update.");
        var version = match.Groups[1].Value;
        var expected = version.Contains('-') ? "Beta" : "Stable";
        if (expected == "Beta" && channel != expected) throw new InvalidDataException("Beta disabled.");
        var json = Path.ChangeExtension(path, ".json");
        for(var dir = new DirectoryInfo(Path.GetDirectoryName(path)!); dir != null; dir = dir.Parent)
            CheckPath(dir.FullName);
        foreach(var file in new[]{path,json,json+".sig"}) CheckPath(file);
        using var held = File.OpenRead(path);
        var manifest = ReadBounded(json,ManifestLimit);
        var signature=ReadBounded(json+".sig",SignatureLimit);
        long size = EccUpdateVerifier.ValidateManifest(manifest,signature,version,expected);
        if (held.Length != size) throw new InvalidDataException("Wrong package size.");
        token.ThrowIfCancellationRequested();
        if(target==null)EccUpdateVerifier.ValidatePackage(path,manifest);
        else{
            // The signed metadata and held source stream describe one release.
            // Verify its temporary copy before displacing any current cache file.
            if(!Path.IsPathFullyQualified(target)||!char.IsAsciiLetter(target[0])||target[1]!=':'||
               new DriveInfo(target[..3]).DriveType!=DriveType.Fixed||
               !Path.GetFileName(target).Equals(Path.GetFileName(path),StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("Wrong staging target.");
            var directory=Path.GetDirectoryName(target)!;
            var root=new DirectoryInfo(directory).Parent?.Parent?.Parent?.FullName??throw new InvalidDataException();
            if(!string.Equals(Path.GetFullPath(directory),Path.Combine(root,"Requirements","Updates",version),StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("Wrong staging directory.");
            StorageInventory.CheckOwnership(root);
            var parents=new Stack<string>();
            for(var dir=new DirectoryInfo(directory);dir!=null;dir=dir.Parent)parents.Push(dir.FullName);
            while(parents.TryPop(out var parent))CheckPath(parent);
            RetryCleanup(directory);
            var needed=checked(size+manifest.Length+signature.Length);
            if((availableBytes??AvailableBytes)(directory)<needed)throw new IOException("Insufficient backup space.");
            token.ThrowIfCancellationRequested();
            var temp=Path.Combine(directory,Guid.NewGuid().ToString("N"));
            var scratch=new Scratch(root);
            try{
                using(var output=scratch.Create(temp+".part")){
                    var buffer=new byte[81920];
                    int read;
                    while((read=held.Read(buffer))>0){
                        token.ThrowIfCancellationRequested();
                        output.Write(buffer,0,read);
                    }
                }
                EccUpdateVerifier.ValidatePackage(temp+".part",manifest);
                using(var file=scratch.Create(temp+".json"))file.Write(manifest);
                using(var file=scratch.Create(temp+".json.sig"))file.Write(signature);
                token.ThrowIfCancellationRequested();
                StorageInventory.CheckOwnership(root);
                PublishVerified(temp,target);
            }finally{scratch.Clear();}
        }
        token.ThrowIfCancellationRequested();
        return version;
    }

    // Both update paths publish the same three members. A sharing violation on
    // the final ZIP must not leave a previous cache with unrelated metadata.
    private static void PublishVerified(string temp,string target)
    {
        var journal=new Stack<(string Destination,string? Backup)>();
        try{
            foreach(string suffix in new[]{".json",".json.sig",".zip"}){
                string destination=Path.ChangeExtension(target,suffix);
                string source=temp+(suffix==".zip"?".part":suffix);
                string? backup=null;
                if(File.Exists(destination)){
                    CheckPath(destination);
                    backup=source+".previous";
                    File.Replace(source,destination,backup);
                }else File.Move(source,destination);
                journal.Push((destination,backup));
            }
        }catch{
            while(journal.TryPop(out var entry)){
                if(entry.Backup!=null)File.Replace(entry.Backup,entry.Destination,null);
                else File.Delete(entry.Destination);
            }
            throw;
        }
        foreach(var entry in journal)
            if(entry.Backup!=null)File.Delete(entry.Backup);
    }

    // Never sweep names that resemble abandoned downloads. Only the creating
    // process can attribute a locked scratch file to one of its own attempts.
    private static readonly System.Collections.Concurrent.ConcurrentDictionary<string,DiagnosticExports.Identity>
        BlockedCleanup=new(StringComparer.OrdinalIgnoreCase);

    private static void RetryCleanup(string directory)
    {
        foreach(var item in BlockedCleanup){
            if(!string.Equals(Path.GetDirectoryName(item.Key),directory,StringComparison.OrdinalIgnoreCase))continue;
            if(!RemoveScratch(item.Key,item.Value,true))throw new IOException("Close the locked ECC download and retry.");
            BlockedCleanup.TryRemove(item.Key,out _);
        }
    }

    private static bool RemoveScratch(string path,DiagnosticExports.Identity owned,bool retry=false)
    {
        try{
            DiagnosticExports.Check(path);
            File.GetAttributes(path);
            // Delete the opened file, never a replacement at the same name.
            using var handle=DiagnosticExports.CreateFile(path,0x80010000,0,IntPtr.Zero,3,0x00200000,IntPtr.Zero);
            if(handle.IsInvalid){
                if(!retry){
                    // A metadata-only open can identify a file held by a scanner
                    // even if its sharing flags prevent a delete or a read.
                    using var info=DiagnosticExports.CreateFile(path,0,7,IntPtr.Zero,3,0x00200000,IntPtr.Zero);
                    if(!info.IsInvalid){
                        var snapshot=DiagnosticExports.Verify(info,path);
                        if((snapshot.Volume,snapshot.Index,snapshot.Created)==(owned.Volume,owned.Index,owned.Created))
                            BlockedCleanup[path]=snapshot;
                    }
                }
                return false;
            }
            var found=DiagnosticExports.Verify(handle,path);
            if((found.Volume,found.Index,found.Created)!=(owned.Volume,owned.Index,owned.Created)||
               (retry&&found!=owned))return true;
            int remove=1;
            return DiagnosticExports.SetFileInformationByHandle(handle,4,ref remove,4);
        }catch(FileNotFoundException){return true;}
        catch(DirectoryNotFoundException){return true;}
        catch(Exception e) when(e is IOException or UnauthorizedAccessException){return false;}
    }

    private sealed class Scratch(string root)
    {
        private readonly Dictionary<string,DiagnosticExports.Identity> files=new();
        internal void CheckOwner()=>StorageInventory.CheckOwnership(root);
        internal FileStream Create(string path,bool asynchronous=false){
            CheckOwner();
            var stream=new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.None,8192,asynchronous);
            try{
                files.Add(path,DiagnosticExports.Verify(stream.SafeFileHandle,path));
                return stream;
            }catch{stream.Dispose();throw;}
        }
        internal void Clear(){
            // A game may have claimed staging while a response was pending.
            // Do not remove even our own prior scratch in a protected tree.
            CheckOwner();
            bool blocked=false;
            foreach(var item in files){
                if(RemoveScratch(item.Key,item.Value))continue;
                blocked=true;
            }
            if(blocked)throw new IOException("ECC download cleanup is blocked. Close the locked file and retry.");
        }
    }
    internal static Task<string> StageAsync(string root, string version, string channel,
        IProgress<string> progress, CancellationToken token) =>
        Task.Run(() => StageAsync(root, version, channel, progress, token, Client), token);

    internal static Task<string> StageAsync(string root, string version, string channel,
        IProgress<string> progress, CancellationToken token, HttpClient client) =>
        StageAsync(root,version,channel,progress,token,client,null);

    internal static async Task<string> StageAsync(string root, string version, string channel,
        IProgress<string> progress, CancellationToken token, HttpClient client, Func<string,long>? availableBytes)
    {
        token.ThrowIfCancellationRequested();
        if (version is not { Length: <= 64 } ||
            !Regex.IsMatch(version, @"\A(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}(?:-beta\.(?:0|[1-9][0-9]*))?\z") ||
            channel is not ("Stable" or "Beta") || version.Contains('-') && channel != "Beta")
            throw new InvalidDataException("Unsupported ECC release version or channel.");

        if (!Path.IsPathFullyQualified(root) || !char.IsAsciiLetter(root[0]) || root[1]!=':' ||
            new DriveInfo(root[..3]).DriveType!=DriveType.Fixed)
            throw new CapacityException("Download paused. Keep ECC on a local fixed drive so space and recovery can be checked.");
        StorageInventory.CheckOwnership(root);
        var directory = Path.GetFullPath(root);
        var parents = new Stack<string>();
        for (var parent = new DirectoryInfo(directory); parent != null; parent = parent.Parent)
            parents.Push(parent.FullName);
        while (parents.TryPop(out var parentPath)) CheckPath(parentPath);
        foreach (var part in new[] { "Requirements", "Updates" })
        {
            directory = Path.Combine(directory, part);
            DiagnosticExports.Check(directory);
            Directory.CreateDirectory(directory);
            CheckPath(directory);
        }
        directory=Path.Combine(directory,version);
        DiagnosticExports.Check(directory);
        // Only retire a directory created by this attempt. Hold the directory
        // open through the download to prevent a swap before cleanup.
        bool created=CreateDirectory(@"\\?\"+directory,IntPtr.Zero);
        if(!created&&System.Runtime.InteropServices.Marshal.GetLastWin32Error()!=183)
            throw new IOException("Cannot create the ECC download directory.");
        CheckPath(directory);
        using var pin=DiagnosticExports.CreateFile(directory,created?0x10080u:0x80u,3,IntPtr.Zero,3,0x02200000,IntPtr.Zero);
        if(pin.IsInvalid)throw new IOException("Cannot hold the ECC download directory.");
        DiagnosticExports.VerifyFinalPath(pin,directory);
        RetryCleanup(directory);
        var name = $"ECC-{version}-win-x64";
        var target = Path.Combine(directory, name);
        var manifestPath = target + ".json";
        var signaturePath = manifestPath + ".sig";
        var zip = target + ".zip";
        foreach (var path in new[] { manifestPath, signaturePath, zip })
            if (File.Exists(path)) CheckPath(path);

        if (File.Exists(zip) && File.Exists(manifestPath) && File.Exists(signaturePath))
        {
            progress.Report("Rechecking saved ECC update");
            try
            {
                var metadata = ReadBounded(manifestPath, ManifestLimit);
                var size = EccUpdateVerifier.ValidateManifest(metadata, ReadBounded(signaturePath, SignatureLimit), version, channel);
                if (size == new FileInfo(zip).Length)
                {
                    var expanded=EccUpdateVerifier.ValidatePackage(zip, metadata);
                    token.ThrowIfCancellationRequested();
                    (progress as IStagingProgress)?.Verified(size,expanded);
                    return zip;
                }
            }
            catch (Exception error) when (error is InvalidDataException or System.Security.Cryptography.CryptographicException
                or System.Text.Json.JsonException or FormatException)
            {
                // A damaged cache never bypasses a fresh signed download.
            }
        }

        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(token);
        deadline.CancelAfter(TimeSpan.FromMinutes(15));
        var ct = deadline.Token;
        var url = $"https://github.com/darkjesusmn/Etherium-Command-Center/releases/download/v{version}/{name}";
        var temp = Path.Combine(directory, Guid.NewGuid().ToString("N"));
        var scratch=new Scratch(root);
        try
        {
            progress.Report("Downloading ECC release manifest and signature");
            await FetchAsync(client, url + ".json", temp + ".json", ManifestLimit, null, ct,scratch);
            await FetchAsync(client, url + ".json.sig", temp + ".json.sig", SignatureLimit, null, ct,scratch);
            var manifest = ReadBounded(temp + ".json", ManifestLimit);
            var length = EccUpdateVerifier.ValidateManifest(manifest, ReadBounded(temp + ".json.sig", SignatureLimit), version, channel);
            if (length <= 0 || length > (512L << 20))
                throw new InvalidDataException("ECC package size is outside the download limit.");
            ct.ThrowIfCancellationRequested();
            // Metadata and any older cache already occupy space. The archive is
            // renamed in place. Installation and rollback have a separate check.
            var free = (availableBytes ?? AvailableBytes)(directory);
            ct.ThrowIfCancellationRequested();
            if (free < 0)
                throw new CapacityException("Cannot check ECC download space. Check drive access and retry.");
            var space = $"ECC download needs {length} bytes. {free} bytes available.";
            progress.Report(space);
            if (free < length)
                throw new CapacityException($"{space} Free space on the ECC drive and retry.");
            ct.ThrowIfCancellationRequested();
            progress.Report("Downloading ECC update");
            await FetchAsync(client, url + ".zip", temp + ".part", length, progress, ct,scratch);
            progress.Report("Verifying ECC update");
            var expanded=EccUpdateVerifier.ValidatePackage(temp + ".part", manifest);
            ct.ThrowIfCancellationRequested();
            StorageInventory.CheckOwnership(root);
            // Windows rename opens the parent without sharing DELETE.
            if(created)pin.Dispose();
            PublishVerified(temp,zip);
            (progress as IStagingProgress)?.Verified(length,expanded);
            return zip;
        }
        catch (OperationCanceledException) when (!token.IsCancellationRequested && deadline.IsCancellationRequested)
        {
            throw new TimeoutException("ECC update download timed out.");
        }
        finally
        {
            scratch.Clear();
            if(created&&!pin.IsClosed&&!Directory.EnumerateFileSystemEntries(directory).Any()){
                int remove=1;
                if(!DiagnosticExports.SetFileInformationByHandle(pin,4,ref remove,4))
                    throw new IOException("Cannot remove the empty ECC download directory.");
            }
        }
    }

    private static void CheckPath(string path)
    {
        if ((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0)
            throw new InvalidDataException("Update staging cannot use a linked path.");
    }

    private static byte[] ReadBounded(string path, int limit)
    {
        using var file = File.OpenRead(path);
        if (file.Length > limit) throw new InvalidDataException("Oversized ECC metadata.");
        var data = new byte[(int)file.Length];
        file.ReadExactly(data);
        return data;
    }

    private static async Task FetchAsync(HttpClient client, string url, string path, long limit,
        IProgress<string>? progress, CancellationToken token,Scratch scratch)
    {
        var uri = new Uri(url);
        for (int redirects = 0; ; redirects++)
        {
            using var request = new HttpRequestMessage(HttpMethod.Get, uri);
            request.Headers.UserAgent.ParseAdd("ECC-Desktop");
            using var response = await client.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, token);
            if ((int)response.StatusCode is 301 or 302 or 303 or 307 or 308)
            {
                if (redirects >= 3 || response.Headers.Location is not { IsAbsoluteUri: true } next ||
                    next.Scheme != Uri.UriSchemeHttps || !next.IsDefaultPort || next.UserInfo != "" ||
                    next.IdnHost != "release-assets.githubusercontent.com" || next.Fragment != "")
                    throw new InvalidDataException("Unexpected ECC release redirect.");
                uri = next;
                continue;
            }
            if (response.StatusCode != HttpStatusCode.OK)
                throw new HttpRequestException($"ECC release asset unavailable (HTTP {(int)response.StatusCode}).",null,response.StatusCode);
            if (response.Content.Headers.ContentLength is long length &&
                (length > limit || progress != null && length != limit))
                throw new InvalidDataException("Unexpected ECC asset length.");

            await using var source = await response.Content.ReadAsStreamAsync(token);
            await using var output = scratch.Create(path,true);
            var buffer = new byte[81920];
            long total = 0, last = 0;
            var timer = System.Diagnostics.Stopwatch.StartNew();
            int read;
            while ((read = await source.ReadAsync(buffer, token)) > 0)
            {
                total += read;
                if (total > limit) throw new InvalidDataException("ECC download exceeded its size limit.");
                await output.WriteAsync(buffer.AsMemory(0, read), token);
                if (progress != null && (total == limit || total * 100 / limit >= last + 5))
                {
                    last = total * 100 / limit;
                    var rate = total / Math.Max(timer.Elapsed.TotalSeconds, 0.001);
                    var estimate = timer.ElapsedMilliseconds < 500 || total == limit ? "" :
                        $" · {rate / 1048576:F2} MiB/s · about {Math.Ceiling((limit - total) / rate)} s left";
                    progress.Report($"Downloading ECC update ({last}%, {total} of {limit} bytes) · {Path.GetFileName(url)}{estimate}");
                    scratch.CheckOwner();
                }
            }
            if (total == 0 || progress != null && total != limit)
                throw new InvalidDataException("Incomplete ECC asset.");
            return;
        }
    }
}
