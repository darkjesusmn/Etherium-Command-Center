using System.Net;
using System.Net.Http;
using System.Text.RegularExpressions;

namespace Ecc.Desktop;

internal static class EccUpdateDownload
{
    private const int ManifestLimit = 65536, SignatureLimit = 16 * 1024;
    private static readonly HttpClient Client = new(new HttpClientHandler
    {
        AllowAutoRedirect = false, UseCookies = false, UseDefaultCredentials = false
    }) { Timeout = Timeout.InfiniteTimeSpan };

    // Keep the selected archive locked while authenticating it. Never extract it here.
    internal static string VerifyOffline(string zip, string channel, CancellationToken token)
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
        long size = EccUpdateVerifier.ValidateManifest(manifest,ReadBounded(json+".sig",SignatureLimit),version,expected);
        if (held.Length != size) throw new InvalidDataException("Wrong package size.");
        token.ThrowIfCancellationRequested();
        EccUpdateVerifier.ValidatePackage(path,manifest);
        token.ThrowIfCancellationRequested();
        return version;
    }
    internal static Task<string> StageAsync(string root, string version, string channel,
        IProgress<string> progress, CancellationToken token) =>
        Task.Run(() => StageAsync(root, version, channel, progress, token, Client), token);

    internal static async Task<string> StageAsync(string root, string version, string channel,
        IProgress<string> progress, CancellationToken token, HttpClient client)
    {
        token.ThrowIfCancellationRequested();
        if (version is not { Length: <= 64 } ||
            !Regex.IsMatch(version, @"\A(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}(?:-beta\.(?:0|[1-9][0-9]*))?\z") ||
            channel is not ("Stable" or "Beta") || version.Contains('-') && channel != "Beta")
            throw new InvalidDataException("Unsupported ECC release version or channel.");

        var directory = Path.GetFullPath(root);
        CheckPath(directory);
        foreach (var part in new[] { "Requirements", "Updates", version })
        {
            directory = Path.Combine(directory, part);
            Directory.CreateDirectory(directory);
            CheckPath(directory);
        }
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
                    EccUpdateVerifier.ValidatePackage(zip, metadata);
                    token.ThrowIfCancellationRequested();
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
        try
        {
            progress.Report("Downloading ECC release manifest and signature");
            await FetchAsync(client, url + ".json", temp + ".json", ManifestLimit, null, ct);
            await FetchAsync(client, url + ".json.sig", temp + ".json.sig", SignatureLimit, null, ct);
            var manifest = ReadBounded(temp + ".json", ManifestLimit);
            var length = EccUpdateVerifier.ValidateManifest(manifest, ReadBounded(temp + ".json.sig", SignatureLimit), version, channel);
            if (length <= 0 || length > (512L << 20))
                throw new InvalidDataException("ECC package size is outside the download limit.");
            progress.Report("Downloading ECC update");
            await FetchAsync(client, url + ".zip", temp + ".part", length, progress, ct);
            progress.Report("Verifying ECC update");
            EccUpdateVerifier.ValidatePackage(temp + ".part", manifest);
            ct.ThrowIfCancellationRequested();
            File.Move(temp + ".json", manifestPath, true);
            File.Move(temp + ".json.sig", signaturePath, true);
            File.Move(temp + ".part", zip, true);
            return zip;
        }
        catch (OperationCanceledException) when (!token.IsCancellationRequested && deadline.IsCancellationRequested)
        {
            throw new TimeoutException("ECC update download timed out.");
        }
        finally
        {
            foreach (var suffix in new[] { ".json", ".json.sig", ".part" })
                File.Delete(temp + suffix);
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
        IProgress<string>? progress, CancellationToken token)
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
            await using var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None, 8192, true);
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
                }
            }
            if (total == 0 || progress != null && total != limit)
                throw new InvalidDataException("Incomplete ECC asset.");
            return;
        }
    }
}
