using System.Diagnostics;
using System.Net;
using System.Net.Http;
using System.Net.Http.Json;
using System.Text.Json;

namespace Ecc.Desktop;

internal sealed partial class DiscordChannel
{
    private readonly HttpClient webhookClient=new(webhookTestHandler??new SocketsHttpHandler{
        UseCookies=false,UseProxy=false,AllowAutoRedirect=false,ConnectTimeout=TimeSpan.FromSeconds(4)
    }){Timeout=TimeSpan.FromSeconds(12),MaxResponseContentBufferSize=65536};
    private long webhookRetry;
    private Dictionary<string,string> channelNames=new();
    private string webhookChannelId="";
    private bool resolvingWebhook;
    // One metadata pass per connection, outside the command and poll gate.
    private async Task ResolveChannelNames(Account saved,int current,HttpClient? fixture=null){
        var clock=Stopwatch.StartNew();
        var names=new Dictionary<string,string>();
        var hookId="";
        var client=fixture??webhookClient;
        const string area="Discord · Channels";
        DesktopTrace.Log("DEBUG",area,"Looking up channel labels for Live Logs.");
        try{
            var ids=Routes(saved.settings).Select(r=>r.id).ToList();
            if(saved.webhook.Length>0){
                resolvingWebhook=true;
                try{
                    // Webhook credentials are part of this URL. Never attach the bot token or log the URL.
                    using var result=await client.GetAsync(saved.webhook,shutdown);
                    result.EnsureSuccessStatusCode();
                    using var hook=JsonDocument.Parse(await result.Content.ReadAsByteArrayAsync(shutdown));
                    var id=hook.RootElement.GetProperty("channel_id").GetString();
                    if(id!=null&&Snowflake.IsMatch(id)){
                        hookId=id;
                        if(!ids.Contains(id))ids.Add(id);
                    }
                }catch(Exception) when(!shutdown.IsCancellationRequested){
                    DesktopTrace.Log("ERROR",area,"Webhook channel unavailable. Using the saved label if provided.");
                }finally{
                    if(session==current&&account.webhook==saved.webhook){
                        webhookChannelId=hookId;
                        resolvingWebhook=false;
                    }
                }
            }
            foreach(var id in ids){
                if(disposed||!connected||session!=current||account.webhook!=saved.webhook||shutdown.IsCancellationRequested)return;
                try{
                    using var request=new HttpRequestMessage(HttpMethod.Get,"https://discord.com/api/v10/channels/"+id);
                    request.Headers.Authorization=new("Bot",saved.token);
                    using var result=await client.SendAsync(request,shutdown);
                    if(result.StatusCode==HttpStatusCode.TooManyRequests){
                        DesktopTrace.Log("ERROR",area,"Discord rate limited channel lookup. Keeping saved labels.");
                        break;
                    }
                    result.EnsureSuccessStatusCode();
                    using var doc=JsonDocument.Parse(await result.Content.ReadAsByteArrayAsync(shutdown));
                    var item=doc.RootElement;
                    if(item.GetProperty("id").GetString()==id&&item.GetProperty("name").GetString() is {Length:>0 and <=100} name&&!name.Any(char.IsControl))
                        names[id]=name;
                }catch(Exception) when(!shutdown.IsCancellationRequested){
                    DesktopTrace.Log("ERROR",area,"A channel name was unavailable. Check bot access or assign a label in Bot Settings.");
                }
            }
            if(disposed||!connected||session!=current||account.webhook!=saved.webhook||shutdown.IsCancellationRequested)return;
            channelNames=names;webhookChannelId=hookId;
            post?.Invoke(JsonSerializer.Serialize(new {type="discord.channels",channelNames,webhookChannelId}));
            DesktopTrace.Log("CONTEXT",area,$"Resolved {names.Count} of {ids.Count} channel names. Routing still uses Discord IDs.");
        }catch(Exception){
            if(!shutdown.IsCancellationRequested)DesktopTrace.Log("ERROR",area,"Could not refresh Discord channel labels. Delivery settings are unchanged.");
        }finally{DesktopTrace.Log("PERF",area,"Channel name lookup",clock.Elapsed.TotalMilliseconds);}
    }
    private void ImportClassic(bool automatic=false){
        if(File.Exists(ConfigFile()))throw new Notice("Classic import is available before the first desktop Discord save.");
        var file=new FileInfo(Path.Combine(dataRoot,"Config","Settings.json"));
        if(automatic&&!file.Exists)return;
        if(!file.Exists||file.Length>4000000||file.Attributes.HasFlag(FileAttributes.ReparsePoint))
            throw new Notice("Classic local settings unavailable.");
        using var json=JsonDocument.Parse(File.ReadAllText(file.FullName));
        if(json.RootElement.ValueKind!=JsonValueKind.Object)throw new InvalidDataException();
        var fields=json.RootElement.EnumerateObject().ToLookup(p=>p.Name,StringComparer.OrdinalIgnoreCase);
        JsonElement Field(string name){
            var matches=fields[name].ToArray();
            if(matches.Length>1)throw new InvalidDataException();
            return matches.Length==0?default:matches[0].Value;
        }
        string Read(string name)=>Field(name) is {ValueKind:JsonValueKind.String} v?v.GetString()!.Trim():"";
        var prefix=Read("CommandPrefix");
        var channel=Read("MonitorChannelId");
        var token=Read("BotToken");
        var hook=Read("WebhookUrl");
        if(token==""&&hook==""){
            if(automatic)return;
            throw new Notice("No classic Discord credentials found.");
        }
        // Classic starts its listener when both fields exist. Never infer an allowlist
        // or remotely executable commands from the presence of a bot credential.
        bool enabled=automatic&&new[]{"DiscordEnabled","BotEnabled","AutoStartBot"}.All(k=>Field(k).ValueKind is JsonValueKind.Undefined or JsonValueKind.True);
        bool bot=token.Length>0&&channel.Length>0&&enabled;
        // The Classic listener required a token and channel. Keep standalone
        // webhook credentials available without enabling a new broadcast.
        var revisions=new Dictionary<string,string>();
        var profiles=new DirectoryInfo(Path.Combine(dataRoot,"Profiles"));
        if(bot&&profiles.Exists&&!profiles.Attributes.HasFlag(FileAttributes.ReparsePoint)){
            foreach(var profile in profiles.EnumerateFiles("*.json")){
                if(profile.Length>1000000||profile.Attributes.HasFlag(FileAttributes.ReparsePoint))continue;
                try{
                    var bytes=File.ReadAllBytes(profile.FullName);
                    using var doc=JsonDocument.Parse(System.Text.Encoding.UTF8.GetString(bytes).TrimStart('\uFEFF'));
                    if(doc.RootElement.ValueKind!=JsonValueKind.Object)continue;
                    var property=doc.RootElement.EnumerateObject().FirstOrDefault(p=>p.Name.Equals("Prefix",StringComparison.OrdinalIgnoreCase)).Value;
                    if(property.ValueKind!=JsonValueKind.String||property.GetString()?.ToUpperInvariant() is not string key||!Prefix.IsMatch(key))continue;
                    if(!revisions.TryAdd(key,Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(bytes))))throw new InvalidDataException();
                }catch(JsonException){DesktopTrace.Log("WARN","Discord settings","Skipped an unreadable profile. Review notification routing.");}
            }
        }
        var settings=new Settings(channel,prefix==""?"!":prefix,false,[],[],[],[],
            channels:[new Route(channel,"",true,true,bot)],connectOnStartup:bot,webhookFallback:bot&&hook.Length>0);
        AccountStorage(true,()=>WriteAccount(new Account(settings,token,revisions,hook),true));
        DesktopTrace.Log("CONTEXT","Discord settings",$"Imported Classic credentials for this Windows user. Bound {revisions.Count} profile revisions. Remote commands remain disabled until permissions are reviewed.");
    }
    private async Task SendWebhook(string text,HttpClient? fixture=null){
        if(string.IsNullOrEmpty(account.webhook)||string.IsNullOrWhiteSpace(text)||text.Length>2000||
           text.Contains(account.webhook)||account.token.Length>0&&text.Contains(account.token))
            throw new Notice("Check the saved webhook and message content.");
        if(Environment.TickCount64<webhookRetry)throw new Notice("Webhook rate limited. Wait before retrying.");
        long start=Stopwatch.GetTimestamp();
        DesktopTrace.Log("DEBUG","Discord","Submitting one webhook message.");
        string destination=webhookChannelId;
        try{
            using var result=await (fixture??webhookClient).PostAsJsonAsync(account.webhook+"?wait=true",new {content=text,allowed_mentions=new {parse=Array.Empty<string>()}},shutdown);
            if(result.StatusCode==HttpStatusCode.TooManyRequests){
                webhookRetry=Environment.TickCount64+(long)Math.Clamp(result.Headers.RetryAfter?.Delta?.TotalMilliseconds??60000,1000,86400000);
                throw new Notice("Webhook rate limited. Wait before retrying.");
            }
            if(result.StatusCode!=HttpStatusCode.OK)throw new Notice("Webhook rejected the message. Check destination and permissions.");
            using var receipt=JsonDocument.Parse(await result.Content.ReadAsByteArrayAsync(shutdown));
            if(!Snowflake.IsMatch(receipt.RootElement.GetProperty("id").GetString()!))throw new JsonException();
            if(destination.Length>0&&receipt.RootElement.GetProperty("channel_id").GetString()!=destination)throw new JsonException();
            DesktopTrace.Log("CONTEXT","Discord","Discord confirmed webhook delivery.");
        }catch(Notice){
            DesktopTrace.Log("ERROR","Discord","Discord rejected or rate limited the webhook. Check the delivery status before retrying.");
            throw;
        }
        catch(Exception ex){
            DesktopTrace.Log("ERROR","Discord","No confirmed webhook receipt ("+ex.GetType().Name+"). Check the destination before retrying.");
            throw new Notice("Webhook delivery unconfirmed. Check Discord before retrying.");
        }
        finally{DesktopTrace.Log("PERF","Discord","Webhook request",Stopwatch.GetElapsedTime(start).TotalMilliseconds);}
    }
}
