using System.Diagnostics;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Text.Json;

namespace Ecc.Desktop;

internal static class AgentProviders
{
    // The request handler also catches storage and permission failures. Mark only
    // exceptions already reported by this adapter so REC gets one operator alert.
    private static readonly object AlertSent = new();
    private static readonly object HttpStatus = new();
    internal static bool Reported(Exception error) => error.Data.Contains(AlertSent);
    private const int ResponseLimit = 2 * 1024 * 1024;
    private static readonly HttpClient Client = new(new SocketsHttpHandler
    {
        AllowAutoRedirect = false,
        UseCookies = false,
        UseProxy = false,
        ConnectTimeout = TimeSpan.FromSeconds(8),
        PooledConnectionLifetime = TimeSpan.FromMinutes(5),
        MaxConnectionsPerServer = 3
    }) { MaxResponseContentBufferSize = ResponseLimit };

    // The caller validates LAN origins. Cloud credentials always go to fixed origins.
    internal static async Task<string> RunAsync(string provider, string endpoint, string model,
        string key, string prompt, bool test, CancellationToken token, HttpMessageHandler? handler = null, string area="AI provider")
    {
        long start=Stopwatch.GetTimestamp();
        DesktopTrace.Log("DEBUG",area,test?"Checking provider access with a model list request.":"Preparing a single provider chat request.");
        try{
            var result=await Query(provider,endpoint,model,key,prompt,test,token,handler).ConfigureAwait(false);
            token.ThrowIfCancellationRequested();
            DesktopTrace.Known("CONTEXT",area,test?"The provider returned a readable model list.":"The provider returned a text response. Message contents were excluded.");
            return result;
        }catch(OperationCanceledException) when(token.IsCancellationRequested){
            DesktopTrace.Known("CONTEXT",area,"Provider request cancelled. ECC will not resend it.");
            throw;
        }catch(Exception ex){
            var reason=ex.Message switch {
                "Choose a model and enter a message." or
                "Messages are limited to 8000 characters." or
                "Configure an API key before connecting." or
                "The API key contains invalid characters." or
                "Access denied. Check your API key and model permissions." or
                "The API route or model was not found. Check the endpoint and model name." or
                "Provider limit reached. Check your quota or try again later." or
                "Could not complete the API request. Check connectivity and the 2 MB response limit." or
                "Unexpected API format. Check the provider and API endpoint." => ex.Message,
                "The provider returned no text for this message." => "The provider returned no text. Check model support and response format before retrying.",
                "The provider took too long to respond." => "Provider timeout. Check the model service and its load before retrying.",
                _ when ex.Data[HttpStatus] is int code => $"The provider returned HTTP {code}. Check service availability before retrying.",
                _ => "No usable provider response. Check the selected API address, model and credentials before retrying."
            };
            DesktopTrace.Known("CONTEXT",area,test?"The connection remains unverified.":"No usable reply was received. ECC will not resend this request.");
            DesktopTrace.MonitorError(area,reason+" No automatic resend.");
            ex.Data[AlertSent]=true;
            throw;
        }finally{
            DesktopTrace.Log("PERF",area,"Provider validation, request and response parsing",Stopwatch.GetElapsedTime(start).TotalMilliseconds);
        }
    }
    private static async Task<string> Query(string provider,string endpoint,string model,
        string key,string prompt,bool test,CancellationToken token,HttpMessageHandler? handler)
    {
        token.ThrowIfCancellationRequested();
        var origin = provider switch
        {
            "local" or "hermes" => endpoint.TrimEnd('/'),
            "claude" => "https://api.anthropic.com",
            "grok" => "https://api.grok.com",
            "codex" or "chatgpt" => "https://api.openai.com",
            _ => throw new InvalidDataException("Unknown AI provider.")
        };
        if (provider is not ("local" or "hermes") && string.IsNullOrWhiteSpace(key))
            throw new InvalidDataException("Configure an API key before connecting.");
        if (key.Any(char.IsControl))
            throw new InvalidDataException("The API key contains invalid characters.");
        if (!test && (string.IsNullOrWhiteSpace(model) || string.IsNullOrWhiteSpace(prompt)))
            throw new InvalidDataException("Choose a model and enter a message.");
        if (!test && prompt.Length > 8000)
            throw new InvalidDataException("Messages are limited to 8000 characters.");

        var path = test ? (provider == "local" ? "/api/tags" : "/v1/models") : provider switch
        {
            "local" => "/api/chat",
            "hermes" => "/v1/chat/completions",
            "claude" => "/v1/messages",
            _ => "/v1/responses"
        };
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(token);
        deadline.CancelAfter(TimeSpan.FromSeconds(test ? 10 : 90));
        using var fixture = handler == null ? null : new HttpClient(handler, false)
            { MaxResponseContentBufferSize = ResponseLimit };
        try
        {
            using var request = new HttpRequestMessage(test ? HttpMethod.Get : HttpMethod.Post, origin + path);
            if (provider == "claude")
            {
                request.Headers.Add("x-api-key", key);
                request.Headers.Add("anthropic-version", "2023-06-01");
            }
            else if (key.Length > 0)
                request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", key);
            if (!test)
            {
                var messages = new[] { new { role = "user", content = prompt } };
                request.Content = provider switch
                {
                    "local" => JsonContent.Create(new { model, messages, stream = false, options = new { num_predict = 2048 } }),
                    "claude" or "hermes" => JsonContent.Create(new { model, messages, stream = false, max_tokens = 2048 }),
                    _ => JsonContent.Create(new { model, input = prompt, store = false, max_output_tokens = 2048 })
                };
            }
            deadline.Token.ThrowIfCancellationRequested();
            using var response = await (fixture ?? Client).SendAsync(request, deadline.Token).ConfigureAwait(false);
            deadline.Token.ThrowIfCancellationRequested();
            if (!response.IsSuccessStatusCode) {
                var failure=new InvalidDataException((int)response.StatusCode switch
                {
                    401 or 403 => "Access denied. Check your API key and model permissions.",
                    404 => "The API route or model was not found. Check the endpoint and model name.",
                    429 => "Provider limit reached. Check your quota or try again later.",
                    _ => $"The provider returned HTTP {(int)response.StatusCode}."
                });
                // The numeric HTTP status is safe to report. The reason phrase
                // and response body can contain private provider data.
                failure.Data[HttpStatus]=(int)response.StatusCode;
                throw failure;
            }
            // Ambiguous content must never turn a refusal into a proposal.
            using var document = JsonDocument.Parse(await response.Content.ReadAsByteArrayAsync(deadline.Token).ConfigureAwait(false),
                new JsonDocumentOptions { AllowDuplicateProperties = false });
            var root = document.RootElement;
            if (test)
            {
                var models = root.GetProperty(provider == "local" ? "models" : "data");
                return models.GetArrayLength() == 0
                    ? "Connected. The provider listed no models."
                    : "Connected. The provider returned its model list.";
            }
            var reply = provider switch
            {
                "local" => Message(root),
                "hermes" => Message(root.GetProperty("choices")[0]),
                "claude" => string.Join("\n", TextBlocks(root, "text")),
                _ => string.Join("\n", root.GetProperty("output").EnumerateArray()
                    .Where(item => item.GetProperty("type").GetString() == "message")
                    .SelectMany(item => TextBlocks(item, "output_text")))
            };
            if (string.IsNullOrWhiteSpace(reply))
                throw new InvalidDataException("The provider returned no text for this message.");
            return reply.Trim();
        }
        catch (OperationCanceledException) when (!token.IsCancellationRequested)
        {
            throw new InvalidDataException("The provider took too long to respond.");
        }
        catch (HttpRequestException)
        {
            throw new InvalidDataException("Could not complete the API request. Check connectivity and the 2 MB response limit.");
        }
        catch (Exception ex) when (ex is JsonException or KeyNotFoundException or InvalidOperationException
                                   or IndexOutOfRangeException or FormatException)
        {
            throw new InvalidDataException("Unexpected API format. Check the provider and API endpoint.");
        }
    }

    private static string? Message(JsonElement item) =>
        item.GetProperty("message").GetProperty("content").GetString();

    private static IEnumerable<string?> TextBlocks(JsonElement item, string type) =>
        item.GetProperty("content").EnumerateArray()
            .Where(block => block.GetProperty("type").GetString() == type)
            .Select(block => block.GetProperty("text").GetString());
}
