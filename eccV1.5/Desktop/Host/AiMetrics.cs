using System.Diagnostics;
using System.Net.Http;
using System.Text.Json;

namespace Ecc.Desktop;

// Passive reader for Patch Monitor v5 worker packets. Run only in the sampling
// worker. Keep session IDs, titles, paths, prompts and event text out of the UI.
internal sealed class AiMetrics : IDisposable
{
    private const int PacketLimit = 262144;
    private readonly string[] candidates;
    private readonly HttpClient client;
    private readonly string agentPath;
    private long revision=-1, retryAfter;
    private (string endpoint,string key) local=("","");
    private string? probeError;
    private string? lastState, lastError;

    internal AiMetrics(string root,HttpMessageHandler? transport=null)
    {
        agentPath=Path.Combine(root,"Config","DesktopAgents.dat");
        client=new HttpClient(transport??new SocketsHttpHandler {
            AllowAutoRedirect=false,UseProxy=false,UseCookies=false,
            ConnectTimeout=TimeSpan.FromSeconds(3),MaxResponseHeadersLength=16
        }) {Timeout=TimeSpan.FromSeconds(6),MaxResponseContentBufferSize=PacketLimit};
        var configured = Environment.GetEnvironmentVariable("ECC_PATCH_MONITOR_DIR");
        const string monitor = "Patch-Monitor-Dashboard-v5";
        candidates = string.IsNullOrWhiteSpace(configured)
            ? [root, Path.Combine(root, monitor), Path.Combine(root, "..", monitor)]
            : [configured];
        DesktopTrace.Log("DEBUG","AI metrics","Checking Patch snapshots and the configured Local LLM endpoint. Unconfigured agents are skipped.");
    }

    // Check each component before descending. A redirected parent, mapped
    // drive, UNC override or symlink must never turn a local read into LAN I/O.
    private static string? Sources(string folder)
    {
        if (folder.Length < 3 || !char.IsAsciiLetter(folder[0]) || folder[1] != ':' ||
            folder[2] is not ('/' or '\\') || folder.AsSpan(2).Contains(':')) return null;
        var path = Path.GetFullPath(Path.Combine(folder, "Patch-Dashboard-Data", "sources"));
        var current = path[..3];
        if (new DriveInfo(current).DriveType != DriveType.Fixed) return null;
        foreach (var component in path[3..].Split('\\', StringSplitOptions.RemoveEmptyEntries))
        {
            current = Path.Combine(current, component);
            if (!Directory.Exists(current) || (File.GetAttributes(current) & FileAttributes.ReparsePoint) != 0) return null;
        }
        return current;
    }

    private static JsonElement Read(JsonElement obj, string key) =>
        obj.ValueKind == JsonValueKind.Object && obj.TryGetProperty(key, out var v) ? v : default;
    private static string? Text(JsonElement obj, string key) =>
        Read(obj,key) is { ValueKind: JsonValueKind.String } s ? s.GetString() : null;
    private static long? Count(JsonElement obj, string key) =>
        Read(obj,key) is { ValueKind: JsonValueKind.Number } v && v.TryGetInt64(out var n) && n is >= 0 and <= 9007199254740991 ? n : null;
    private static double? Number(JsonElement obj, string key) =>
        Read(obj,key) is { ValueKind: JsonValueKind.Number } v && v.TryGetDouble(out var n) && n >= 0 && double.IsFinite(n) ? n : null;
    private static double? GiB(long? bytes) => bytes.HasValue ? Math.Round(bytes.Value / 1073741824d, 3) : null;
    private static string? Label(string? value)
    {
        if (string.IsNullOrWhiteSpace(value) || value.Length > 160) return null;
        return new string(value.Where(c => char.IsLetterOrDigit(c) || " .:/_-+".Contains(c)).ToArray());
    }

    private static async Task<JsonElement> Packet(string dir, string name, CancellationToken token)
    {
        var path = Path.Combine(dir, name + ".json");
        if (!File.Exists(path) || (File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0) return default;
        await using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 4096, true);
        if (stream.Length is <= 0 or > PacketLimit) throw new InvalidDataException();
        byte[] bytes = new byte[stream.Length];
        await stream.ReadExactlyAsync(bytes, token).ConfigureAwait(false);
        using var doc = JsonDocument.Parse(bytes, new JsonDocumentOptions { MaxDepth = 16 });
        var packet = doc.RootElement;
        if (Text(packet,"source") != name || Text(packet,"status") is not ("ok" or "partial")) return default;
        var stamp = Read(packet,"updated_at");
        if (stamp.ValueKind != JsonValueKind.String || !stamp.TryGetDateTimeOffset(out var when)
            || (DateTimeOffset.UtcNow - when).TotalSeconds is > 20 or < -5) return default;
        var data = Read(packet,"data");
        return data.ValueKind == JsonValueKind.Object ? data.Clone() : default;
    }

    internal async Task<object> SampleAsync(CancellationToken token)
    {
        long start=Stopwatch.GetTimestamp();
        try{return await ReadSnapshotAsync(token).ConfigureAwait(false);}
        catch(OperationCanceledException) when(token.IsCancellationRequested){throw;}
        catch(Exception ex){
            DesktopTrace.Log("ERROR","AI metrics","Snapshot read interrupted ("+ex.GetType().Name+"). The next sample will retry.");
            throw;
        }finally{
            var ms=Stopwatch.GetElapsedTime(start).TotalMilliseconds;
            if(++sampleCount%12==1||ms>=500)
                DesktopTrace.Log("PERF","AI metrics","Read Patch snapshots and checked the local model list",ms);
        }
    }
    private long sampleCount;
    private async Task<object> ReadSnapshotAsync(CancellationToken token)
    {
        string? error = null;
        var sources = new Dictionary<string,JsonElement>();
        foreach (var folder in candidates)
        {
            token.ThrowIfCancellationRequested();
            try
            {
                var dir = Sources(folder);
                if (dir == null) continue;
                foreach (var name in new[] {"ollama", "hermes", "phase", "process"})
                {
                    try
                    {
                        var data = await Packet(dir, name, token).ConfigureAwait(false);
                        if (data.ValueKind == JsonValueKind.Object) sources.Add(name, data);
                    }
                    catch (Exception ex) when (ex is IOException or JsonException or UnauthorizedAccessException or InvalidDataException)
                    { error = $"Cannot read the Patch {name} snapshot. Check the worker and local file permissions."; }
                }
                if (sources.Count != 0) break;
            }
            catch (Exception ex) when (ex is ArgumentException or IOException or UnauthorizedAccessException or NotSupportedException)
            { error = "Cannot read the local Patch Monitor folder. Check its path and permissions."; }
        }
        var patch = sources.Count != 0;
        var ollamaData = sources.GetValueOrDefault("ollama");
        var modelList = Read(ollamaData, "models");
        var ollama = Text(ollamaData,"status") == "Connected" && modelList.ValueKind == JsonValueKind.Array;
        var configured=ollamaData.ValueKind!=JsonValueKind.Undefined;
        if (!ollama)
        {
            var stamp=File.Exists(agentPath)?File.GetLastWriteTimeUtc(agentPath).Ticks:0;
            if(stamp!=revision){
                local=("","");probeError=null;retryAfter=0;
                try{
                    local=DesktopWindow.ReadMetricsEndpoint(agentPath);
                    revision=stamp;
                }catch(Exception ex) when(ex is IOException or UnauthorizedAccessException or InvalidDataException or JsonException or System.Security.Cryptography.CryptographicException){
                    error="Cannot load Local LLM settings. Review AI Agents under this Windows account.";
                }
            }
            configured|=local.endpoint!="";
        }
        if(!ollama && local.endpoint!="" && Environment.TickCount64>=retryAfter){
            probeError=null;
            try
            {
                using var request=new HttpRequestMessage(HttpMethod.Get,local.endpoint+"/api/ps");
                if(local.key!="")request.Headers.Authorization=new("Bearer",local.key);
                using var response=await client.SendAsync(request,token).ConfigureAwait(false);
                response.EnsureSuccessStatusCode();
                var bytes=await response.Content.ReadAsByteArrayAsync(token).ConfigureAwait(false);
                using var doc = JsonDocument.Parse(bytes, new JsonDocumentOptions {MaxDepth=16});
                var list = Read(doc.RootElement,"models");
                ollama = list.ValueKind == JsonValueKind.Array;
                if (ollama) modelList = list.Clone();
                else probeError = "Ollama returned an invalid model list.";
            }
            catch (OperationCanceledException) when (!token.IsCancellationRequested) { probeError = "Local Ollama model list timed out. Check the Local LLM address in AI Agents."; }
            catch (HttpRequestException ex) { probeError=ex.StatusCode!=null?$"Local Ollama returned HTTP {(int)ex.StatusCode}.":"Cannot reach the configured Local LLM. Check the address and service."; }
            catch (JsonException) { probeError = "Ollama returned an unreadable model list."; }
            if(probeError!=null)retryAfter=Environment.TickCount64+30000;
        }
        if(ollama){probeError=null;retryAfter=0;}
        error??=probeError;
        token.ThrowIfCancellationRequested();
        var models = new List<object>();
        if (ollama)
        {
            foreach (var model in modelList.EnumerateArray().Take(64))
            {
                var name = Label(Text(model, "name") ?? Text(model, "model"));
                if (string.IsNullOrWhiteSpace(name)) continue;
                models.Add(new {name, sizeGiB=GiB(Count(model,"size")), vramGiB=GiB(Count(model,"size_vram")),
                    context=Count(model,"context_length")});
            }
        }
        var sessions = Read(sources.GetValueOrDefault("hermes"),"sessions");
        var latest = sessions.ValueKind == JsonValueKind.Array && sessions.GetArrayLength()>0 ? sessions[0] : default;
        bool? hermes = sources.ContainsKey("hermes") ? latest.ValueKind == JsonValueKind.Object : null;
        var observer = sources.GetValueOrDefault("phase");
        var phase = Text(observer,"confidence") == "confirmed_event" ? Label(Text(observer,"phase_label")) : null;
        var runner = sources.GetValueOrDefault("process");
        var state = $"Patch snapshots {(patch?"available":"unavailable")}. Ollama {(ollama?"connected":configured?"unavailable":"not configured")}. Hermes session counters {(hermes==true?"available":"unavailable")}.";
        if (state != lastState) DesktopTrace.Log("CONTEXT","AI metrics",lastState=state);
        if (error != null && lastError != error) DesktopTrace.Log("ERROR","AI metrics",error);
        lastError = error;
        return new
        {
            patch, ollama, configured, models, hermes, phase,
            promptTokens=Count(latest,"input_tokens"), outputTokens=Count(latest,"output_tokens"),
            cacheReadTokens=Count(latest,"cache_read_tokens"), cacheWriteTokens=Count(latest,"cache_write_tokens"),
            apiCalls=Count(latest,"api_call_count") ?? Count(latest,"api_calls"),
            requestMs=Number(observer,"last_request_ms"), firstTextMs=Number(observer,"first_text_delta_ms"),
            phaseAgeSeconds=Number(observer,"age_seconds"), runnerCount=Count(runner,"runner_processes"),
            runnerGiB=Number(runner,"runner_working_set_gib"),
            note=error ?? (!configured?"For Ollama readings, save the Local LLM API server in AI Agents.":patch ? "Patch Monitor · Latest saved Hermes session and observed events only."
                : "No current Patch snapshots. Set ECC_PATCH_MONITOR_DIR to the local Patch Monitor folder for Hermes metrics.")
        };
    }

    public void Dispose() => client.Dispose();
}
