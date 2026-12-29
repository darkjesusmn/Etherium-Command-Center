using System.Net.Http;
using System.Reflection;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Ecc.Desktop;

internal static class EccReleaseFeed
{
    private const string Repo = "darkjesusmn/Etherium-Command-Center";
    internal static readonly string Current = typeof(EccReleaseFeed).Assembly
        .GetCustomAttribute<AssemblyInformationalVersionAttribute>()!.InformationalVersion;
    private static readonly HttpClient Client = new(new HttpClientHandler { AllowAutoRedirect = false })
    {
        Timeout = TimeSpan.FromSeconds(12),
        MaxResponseContentBufferSize = 2 * 1024 * 1024
    };

    internal static Task<object> CheckAsync(bool beta, CancellationToken token = default) => CheckAsync(beta, Client, token);

    internal static async Task<object> CheckAsync(bool beta, HttpClient client, CancellationToken token = default)
    {
        using var request = new HttpRequestMessage(HttpMethod.Get, $"https://api.github.com/repos/{Repo}/releases?per_page=100");
        request.Headers.UserAgent.ParseAdd($"ECC-Desktop/{Current}");
        request.Headers.Accept.ParseAdd("application/vnd.github+json");
        using var response = await client.SendAsync(request, HttpCompletionOption.ResponseContentRead, token).ConfigureAwait(false);
        response.EnsureSuccessStatusCode();
        using var json = JsonDocument.Parse(await response.Content.ReadAsByteArrayAsync(token).ConfigureAwait(false));
        return SelectRelease(json.RootElement, beta);
    }

    private static readonly Regex Tag = new(
        @"\A[vV]?(?<version>(?<core>(?:0|[1-9][0-9]*)\.(?:0|[1-9][0-9]*)\.(?:0|[1-9][0-9]*))(?:-(?<pre>[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*))?(?:\+[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*)?)\z",
        RegexOptions.NonBacktracking);

    internal static object SelectRelease(JsonElement releases, bool beta)
    {
        if (releases.ValueKind != JsonValueKind.Array) throw new JsonException("Expected a release list.");
        var current = Tag.Match(Current);
        Match? best = null;
        bool packaged = false;
        long? archiveBytes = null;
        string notes = "", url = "";
        foreach (var item in releases.EnumerateArray())
        {
            if (item.ValueKind != JsonValueKind.Object ||
                !item.TryGetProperty("draft", out var draft) || draft.ValueKind != JsonValueKind.False ||
                !item.TryGetProperty("prerelease", out var preview) ||
                preview.ValueKind is not (JsonValueKind.True or JsonValueKind.False) ||
                !item.TryGetProperty("tag_name", out var tag) || tag.ValueKind != JsonValueKind.String ||
                tag.GetString() is not { Length: <= 200 } raw) continue;
            var candidate = Tag.Match(raw);
            if (!candidate.Success) continue;
            var pre = candidate.Groups["pre"].Value;
            if (!beta && (preview.GetBoolean() || pre.Length > 0)) continue;
            if (pre.Split('.').Any(id => id.Length > 1 && id[0] == '0' && id.All(char.IsAsciiDigit))) continue;

            var version = candidate.Groups["version"].Value;
            var stem = $"ECC-{version}-win-x64";
            bool complete = raw == "v" + version && preview.GetBoolean() == (pre.Length > 0)
                && version.Length <= 64 && !version.Contains('+') && (pre.Length == 0 || Regex.IsMatch(pre, @"\Abeta\.[0-9]+\z"))
                && item.TryGetProperty("assets", out var assets) && assets.ValueKind == JsonValueKind.Array
                && new[]{".zip",".json",".json.sig"}.All(ext => assets.EnumerateArray().Any(a =>
                    a.ValueKind == JsonValueKind.Object && a.TryGetProperty("name",out var n) &&
                    n.ValueKind == JsonValueKind.String && n.GetString() == stem + ext));
            if (packaged && !complete) continue;
            if (complete == packaged && best != null && Compare(candidate, best) <= 0) continue;
            packaged = complete;
            archiveBytes = complete ? ArchiveHint(item.GetProperty("assets"), stem + ".zip") : null;
            best = candidate;
            url = $"https://github.com/{Repo}/releases/tag/{Uri.EscapeDataString(raw)}";
            notes = item.TryGetProperty("body", out var body) && body.ValueKind == JsonValueKind.String
                ? body.GetString() ?? "" : "";
        }
        return new {
            installedVersion = Current, version = best?.Groups["version"].Value ?? "", notes, url,
            available = best != null && Compare(best, current) > 0,
            packaged, archiveBytes, metadataOnly = true, installable = false
        };
    }

    // Display only. The signed manifest controls the actual download.
    private static long? ArchiveHint(JsonElement assets, string filename)
    {
        long? result = null;
        foreach (var asset in assets.EnumerateArray())
        {
            if (asset.ValueKind != JsonValueKind.Object || !asset.TryGetProperty("name", out var name) ||
                name.ValueKind != JsonValueKind.String || name.GetString() != filename) continue;
            if (result.HasValue || !asset.TryGetProperty("size", out var size) ||
                size.ValueKind != JsonValueKind.Number || !size.TryGetInt64(out var bytes) ||
                bytes <= 0 || bytes > (512L << 20)) return null;
            result = bytes;
        }
        return result;
    }

    internal static bool Newer(string version) => Tag.Match(version) is {Success:true} candidate && Compare(candidate,Tag.Match(Current))>0;

    private static int Compare(Match left, Match right)
    {
        foreach (var group in new[] { "core", "pre" })
        {
            var a = left.Groups[group].Value;
            var b = right.Groups[group].Value;
            if (a == b) continue;
            if (a.Length == 0 || b.Length == 0) return a.Length == 0 ? 1 : -1;
            var x = a.Split('.');
            var y = b.Split('.');
            for (int i = 0; i < Math.Min(x.Length, y.Length); i++)
            {
                if (x[i] == y[i]) continue;
                bool nx = x[i].All(char.IsAsciiDigit), ny = y[i].All(char.IsAsciiDigit);
                if (nx != ny) return nx ? -1 : 1;
                if (nx && x[i].Length != y[i].Length) return x[i].Length.CompareTo(y[i].Length);
                return string.CompareOrdinal(x[i], y[i]);
            }
            return x.Length.CompareTo(y.Length);
        }
        return 0;
    }
}
