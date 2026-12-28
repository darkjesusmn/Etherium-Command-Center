using System.Buffers.Binary;
using System.Diagnostics;
using System.Text;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;

namespace Ecc.Desktop;

internal sealed partial class DiscordChannel(string root,string dataRoot,CancellationToken shutdown,
    Func<string,string,string,DiscordOrigin,Action<string>,Task<string>> command,System.Net.Http.HttpMessageHandler? aiTestHandler,
    System.Net.Http.HttpMessageHandler? webhookTestHandler=null) : IDisposable
{
    private readonly SemaphoreSlim gate=new(1);
    private readonly List<JsonElement> messages=[];
    private readonly List<JsonElement> newRows=[];
    // Keep claims across worker swaps, independently of the short chat history.
    private readonly HashSet<string> claimedCommands=[];
    private readonly Queue<string> commandOrder=new();
    private DiscordOrigin? ClaimCommand(JsonElement action,string channel){
        if(!action.TryGetProperty("messageId",out var id)||id.ValueKind!=JsonValueKind.String||
           id.GetString() is not string key||key.Length is <1 or >20||!key.All(char.IsAsciiDigit)||
           !action.TryGetProperty("sentAt",out var time)||time.ValueKind!=JsonValueKind.Number||!time.TryGetInt64(out var stamp)||
           !action.TryGetProperty("channelId",out var source)||source.GetString()!=channel||
           !action.TryGetProperty("authorId",out var user)||!account.settings.allowedUsers.Contains(user.GetString())){
            DesktopTrace.Log("ERROR","Discord","Skipped a command with missing message details or an unapproved sender or channel.");
            return null;
        }
        var origin=new DiscordOrigin(key,stamp,action.TryGetProperty("requester",out var who)?who.GetString()??"":"");
        if(!origin.Fresh(DateTimeOffset.UtcNow.ToUnixTimeMilliseconds())){
            DesktopTrace.Log("ERROR","Discord","Skipped a command outside the allowed message time window. Check the system clock and server state.");
            return null;
        }
        if(!claimedCommands.Add(key)){
            DesktopTrace.Log("DEBUG","Discord","Ignored a duplicate command message.");
            return null;
        }
        commandOrder.Enqueue(key);
        if(commandOrder.Count>8192)claimedCommands.Remove(commandOrder.Dequeue());
        return origin;
    }
    private readonly SortedDictionary<int,string> failedPolls=new();
    private string ListenerStatus()=>failedPolls.Count==0?"Connected":
        "Polling interrupted for configured channel(s) "+string.Join(", ",failedPolls.Keys)+
        ". Channel "+failedPolls.First().Key+": "+failedPolls.First().Value;
    private Process? process;
    private Settings? commandSettings;
    private bool connected,disposed,disconnectRequested,startupChecked;
    private string status="Disconnected",botName="",botId="";
    private long retryAt,lastPerf;
    private int page;
    private Action<string>? post;
    private sealed class Notice(string reason,bool safeToRetry=false):Exception(reason){
        internal bool SafeToRetry=>safeToRetry;
    }

    internal void Attach(CoreWebView2 core,Uri home){
        bool Local(string url)=>Uri.TryCreate(url,UriKind.Absolute,out var u)&&u.GetLeftPart(UriPartial.Path)==home.GetLeftPart(UriPartial.Path);
        post=json=>{
            if(disposed||shutdown.IsCancellationRequested)return;
            try{if(Local(core.Source))core.PostWebMessageAsJson(json);}
            catch(Exception){DesktopTrace.Log("WARN","Discord","View changed before a bot update could be displayed.");}
        };
        core.NavigationStarting+=(_,_)=>page++;
        core.WebMessageReceived+=async(_,e)=>{
            if(draining||disposed||shutdown.IsCancellationRequested||!Local(e.Source))return;
            var raw=e.WebMessageAsJson;
            if(raw.Length>MaxSettingsBytes||!raw.Contains("discord.request",StringComparison.Ordinal))return;
            int generation=page,id=0;
            updateRequests++;
            try{
                using var doc=await Task.Run(()=>JsonDocument.Parse(raw));
                var body=doc.RootElement;
                if(body.GetProperty("type").GetString()!="discord.request")return;
                id=body.GetProperty("requestId").GetInt32();
                var input=body.GetProperty("profile");
                var op=input.GetProperty("op").GetString()!;
                if(op is not ("Get" or "Variants" or "ImportClassic" or "Save" or "Connect" or "Disconnect" or "Send" or "ExportReplies"))throw new InvalidDataException();
                if(page!=generation)return;
                if(op!="Save"&&raw.Length>8*1024*1024){
                    post(JsonSerializer.Serialize(new {requestId=id,error="Request too large. Use PNG or JPEG files up to 2 MiB each."}));
                    return;
                }
                if(op=="ExportReplies"){
                    await ExportReplies(input,id,generation,PickReplyPath);
                    return;
                }
                if(op=="Disconnect")disconnectRequested=true;
                await Handle(op,input,id,generation);
            }catch(Exception ex){
                DesktopTrace.Log("ERROR","Discord","Desktop request interrupted ("+ex.GetType().Name+"). Check bot status before retrying.");
                if(id!=0&&page==generation)post(JsonSerializer.Serialize(new {requestId=id,error="Discord request interrupted."}));
            }finally{updateRequests--;}
        };
        _=PollLoop();
    }
    private bool exportingReplies;
    private string? PickReplyPath(){
        using var picker=new SaveFileDialog{
            Title="Export Discord replies to a new file",InitialDirectory=dataRoot,FileName="ECC-replies.json",
            Filter="Discord replies (*.json)|*.json",DefaultExt="json",AddToRecent=false,RestoreDirectory=true,
            DereferenceLinks=false,OverwritePrompt=false,CheckWriteAccess=false
        };
        return picker.ShowDialog(Form.ActiveForm)==DialogResult.OK?picker.FileName:null;
    }
    private async Task ExportReplies(JsonElement input,int id,int generation,Func<string?> chooseFile){
        var area=DesktopTrace.Context("Discord · Export replies",id,default);
        var watch=Stopwatch.StartNew();
        bool saved=false,ownsPicker=false;
        string? error=null;
        bool Current()=>!disposed&&!draining&&generation==page&&!shutdown.IsCancellationRequested;
        try{
            DesktopTrace.Log("DEBUG",area,"Checking saved custom replies for export.");
            if(exportingReplies)throw new Notice("A reply export is already open.");
            exportingReplies=ownsPicker=true;
            if(!input.TryGetProperty("expectedRevision",out var revision)||revision.ValueKind!=JsonValueKind.String||
               !input.TryGetProperty("ids",out var ids)||ids.ValueKind!=JsonValueKind.Array||ids.GetArrayLength()>MaxReplyRules)
                throw new Notice("Reload Manage Replies and choose saved replies to export.");
            async Task<Account> ReadSaved(){
                if(!await gate.WaitAsync(25000,shutdown))throw new Notice("Discord is busy. Try the export again.");
                try{
                    if(!loaded||revision.GetString()!=settingsRevision)
                        throw new Notice("Saved replies changed. Reload Manage Replies before exporting.");
                    return account;
                }finally{gate.Release();}
            }
            var source=await ReadSaved();
            var chosen=new HashSet<Guid>();
            foreach(var item in ids.EnumerateArray()){
                if(item.ValueKind!=JsonValueKind.String||!Guid.TryParse(item.GetString(),out var key)||!chosen.Add(key))
                    throw new Notice("Check the selected reply IDs before exporting.");
            }
            var rules=source.settings.replies.Where(r=>chosen.Count==0||chosen.Contains(Guid.Parse(r.id))).ToArray();
            if(rules.Length==0||chosen.Count>0&&rules.Length!=chosen.Count)
                throw new Notice("Reload Manage Replies and select existing rules.");
            // Leave the WebView callback and release the bot gate before showing modal UI.
            await Task.Yield();
            if(Current()&&chooseFile() is string path&&Current()){
                await ReadSaved();
                if(Current()){
                    await Task.Run(()=>WriteReplyExport(path,source,rules),shutdown);
                    saved=true;
                }
            }
            DesktopTrace.Log("CONTEXT",area,saved?"Exported custom replies without bot settings.":"Cancelled the reply export.");
        }catch(Notice ex){error=ex.Message;}
        catch(Exception){error="Could not export. Choose a new .json filename in a writable local folder outside Profiles and Config.";}
        finally{
            if(ownsPicker)exportingReplies=false;
            if(error!=null)DesktopTrace.Log("ERROR",area,"Could not export the selected replies. No existing file was replaced.");
            DesktopTrace.Log("PERF",area,"Reply export including file selection",watch.Elapsed.TotalMilliseconds);
        }
        if(Current())post!(JsonSerializer.Serialize(new {requestId=id,error,result=new {saved}}));
    }
    private void WriteReplyExport(string path,Account source,Rule[] rules){
        var directory=Path.GetDirectoryName(path)!;
        if(!path.EndsWith(".json",StringComparison.OrdinalIgnoreCase)||!ProfileChannel.IsProfileFolder(directory)||
           path.AsSpan(2).Contains(':')||new[]{"Profiles","Config"}.Any(name=>Path.GetFullPath(path)
               .StartsWith(Path.Combine(dataRoot,name)+Path.DirectorySeparatorChar,StringComparison.OrdinalIgnoreCase)))
            throw new InvalidDataException();
        var json=JsonSerializer.SerializeToUtf8Bytes(new {format="ecc-replies-v1",rules});
        if(json.Length>MaxSettingsBytes)throw new Notice("Choose fewer replies to stay within 64 MiB.");
        foreach(var secret in new[]{source.token,source.webhook}){
            if(!string.IsNullOrEmpty(secret)&&json.AsSpan().IndexOf(Encoding.UTF8.GetBytes(secret))>=0)
                throw new Notice("Remove bot credentials from reply content before exporting.");
        }
        var temp=Path.Combine(directory,".ecc-export-"+Guid.NewGuid().ToString("N")+".tmp");
        bool created=false;
        try{
            using(var file=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
                created=true;
                file.Write(json);
                file.Flush(true);
            }
            shutdown.ThrowIfCancellationRequested();
            File.Move(temp,path);
            created=false;
        }finally{if(created)File.Delete(temp);}
    }
    internal void ForwardServerUpdate(JsonElement packet){
        post?.Invoke(JsonSerializer.Serialize(new {type="discord.server",servers=packet.GetProperty("servers"),
            logs=packet.TryGetProperty("logs",out var logs)?logs:default(JsonElement?)}));
    }
    private bool draining,drainClosed;
    private string? offShift;
    private JsonElement offlineParts;
    private async Task AnnounceShift(string? text,bool online,int timeoutMs){
        if(!connected||string.IsNullOrWhiteSpace(text))return;
        var timer=Stopwatch.StartNew();
        var area=online?"Discord · On shift":"Discord · Off shift";
        DesktopTrace.Log("DEBUG",area,"Sending the Classic desk announcement to the primary notices channel.");
        try{
            await Send(account.settings.channelId,RenderReply(online?"online":"offline",text),null,timeoutMs);
            DesktopTrace.Log("CONTEXT",area,"Discord confirmed the desk announcement.");
        }catch(Notice){
            DesktopTrace.Log("ERROR",area,"Announcement unconfirmed. Check channel permissions or rate limits. No automatic resend.");
        }catch(Exception ex){
            // Never read a late response as the result of another request.
            connected=false;
            status="Announcement interrupted. Reconnect the bot.";
            CloseWorker();
            DesktopTrace.Log("ERROR",area,"Bot worker interrupted ("+ex.GetType().Name+"). Check Discord before reconnecting.");
        }finally{
            DesktopTrace.Log("PERF",area,"Desk announcement round trip",timer.Elapsed.TotalMilliseconds);
        }
    }
    private async Task EndShift(int timeoutMs){
        var text=offShift;
        offShift=null;
        if(!Routes(account.settings).Any(r=>r.id==account.settings.channelId&&r.notices))return;
        await AnnounceShift(text==null?null:RenderVariant("offline",text,offlineParts),false,timeoutMs);
    }
    internal async Task DrainAsync(){
        if(disposed||draining)return;
        draining=true;
        var timer=Stopwatch.StartNew();
        DesktopTrace.Log("DEBUG","Discord","Waiting up to four seconds for outgoing deliveries.");
        try{
            if(!await gate.WaitAsync(4000,shutdown))throw new TimeoutException();
            gate.Release();
            int initial=outbox.Count;
            for(int i=0;i<initial&&outbox.Count>0;i++){
                var left=TimeSpan.FromSeconds(4)-timer.Elapsed;
                if(left<=TimeSpan.Zero)throw new TimeoutException();
                await Handle("Outbox",default,0,page).WaitAsync(left,shutdown);
            }
            var remaining=4000-(int)timer.ElapsedMilliseconds;
            if(remaining<=0||!await gate.WaitAsync(remaining,shutdown))throw new TimeoutException();
            try{
                newRows.Clear(); // Explicit chat requests already published their snapshot.
                await EndShift(Math.Max(1,4000-(int)timer.ElapsedMilliseconds));
                if(newRows.Count>0)await PushChanges(page);
            }finally{gate.Release();}
            DesktopTrace.Log(outbox.Count==0?"CONTEXT":"ERROR","Discord",$"Exit review finished with {outbox.Count} notifications queued.");
        }catch(Exception ex){
            DesktopTrace.Log("ERROR","Discord","Exit could not confirm all Discord deliveries ("+ex.GetType().Name+").");
        }finally{
            // A timed-out request can return a rate limit before disposal runs.
            drainClosed=true;
            DesktopTrace.Log("PERF","Discord","Shutdown delivery wait",timer.Elapsed.TotalMilliseconds);
        }
    }
    private async Task PollLoop(){
        while(!disposed&&!shutdown.IsCancellationRequested){
            try{
                await Task.Delay(500,shutdown);
                if(disposed||draining)continue;
                if(!connected&&outbox.Count==0)continue;
                if(outbox.Count>0)await Handle("Outbox",default,0,page);
                if(!draining&&Environment.TickCount64>=nextPoll&&connected&&!disconnectRequested&&Environment.TickCount64>=retryAt)
                    await Handle("Poll",default,0,page);
            }catch(OperationCanceledException){return;}
            catch(Exception ex){DesktopTrace.Log("ERROR","Discord","Polling interrupted ("+ex.GetType().Name+").");}
        }
    }
    private async Task Handle(string op,JsonElement input,int id,int generation){
        bool poll=op is "Poll" or "Outbox";
        if(poll){if(!gate.Wait(0))return;}
        else if(op=="Disconnect")await gate.WaitAsync(shutdown);
        else if(!await gate.WaitAsync(25000,shutdown)){
            if(generation==page)post!(JsonSerializer.Serialize(new {requestId=id,error="Discord is busy. Check status before retrying."}));
            return;
        }
        var watch=Stopwatch.StartNew();
        newRows.Clear();
        var area=poll?"Discord · Poll":DesktopTrace.Context("Discord · "+op,id,default);
        var before=status;
        int pollingRoute=0;
        string? error=null;
        bool changed=!poll;
        try{
            if(disposed||draining&&op!="Outbox"||shutdown.IsCancellationRequested||generation!=page&&op!="Disconnect")return;
            try{
                if(!loaded)await Task.Run(Load,shutdown);
                if((op is "Save" or "Send")&&input.TryGetProperty("expectedRevision",out var expected)&&expected.GetString()!=settingsRevision)
                    throw new Notice("Discord settings changed. Reload before continuing.");
                if(op=="Save"&&input.TryGetProperty("attachments",out _))
                    throw new Notice("Uploads are only available when sending a message.");
                if(!poll)DesktopTrace.Log("DEBUG",area,"Processing local bot request.");
                switch(op){
                    case "Variants":{
                        var key=input.GetProperty("key").GetString()!;
                        var game=input.GetProperty("game").GetString()!;
                        if(!builtins.Contains(key)||game is not ("" or "Minecraft" or "ProjectZomboid" or "Hytale" or "7DaysToDie" or "Satisfactory" or "SPT" or "Valheim" or "Palworld"))
                            throw new Notice("Choose a supported message and game.");
                        var catalog=await Exchange(new {action="Variants",key,game});
                        if(page==generation)post!(JsonSerializer.Serialize(new {requestId=id,result=catalog}));
                        return;
                    }
                    case "ImportClassic":
                        if(connected)throw new Notice("Disconnect before importing.");
                        await Task.Run(()=>ImportClassic(),shutdown);
                        break;
                    case "Save":
                        if(input.TryGetProperty("replyRules",out var rules)&&rules.ValueKind==JsonValueKind.True){
                            commandSettings=await Task.Run(()=>SaveReplyRules(input),shutdown);
                            DesktopTrace.Log("CONTEXT",area,"Saved automated replies for the next Discord poll. Command approvals, chat and pending deliveries were preserved.");
                            break;
                        }
                        if(input.TryGetProperty("commandPermissions",out var permissions)&&permissions.ValueKind==JsonValueKind.True){
                            commandSettings=await Task.Run(()=>SaveCommandPermissions(input),shutdown);
                            DesktopTrace.Log("CONTEXT",area,"Saved remote command permissions. The next Discord poll uses the updated rules. Chat and pending deliveries were preserved.");
                            break;
                        }
                        await ApplySettings(input);
                        DesktopTrace.Log("CONTEXT",area,"Saved channel, user permissions and reply rules for this Windows account.");
                        break;
                    case "Connect":
                        if(id==0&&(disconnectRequested||!account.settings.connectOnStartup))return;
                        if(connected)break;
                        disconnectRequested=false;
                        if(account.token.Length<16)throw new Notice("Save a channel and bot token first.");
                        commandSettings=await Task.Run(()=>CommandCatalog(account),shutdown);
                        var shifts=Routes(account.settings).Any(r=>r.id==account.settings.channelId&&r.notices);
                        var info=await Exchange(new {action="Connect",shifts,token=account.token,channelId=account.settings.channelId,
                            channelIds=Routes(account.settings).Select(r=>r.id).ToArray()});
                        botName=info.GetProperty("botName").GetString()!;
                        botId=info.GetProperty("botId").GetString()!;
                        channelNames=new();webhookChannelId="";
                        messages.Clear();
                        foreach(var row in info.GetProperty("messages").EnumerateArray())Add(row);
                        connected=true;status="Connected";routeIndex=0;nextPoll=0;
                        if(shifts){
                            if(info.TryGetProperty("shifts",out var desk)&&desk.ValueKind==JsonValueKind.Object){
                                offShift=desk.GetProperty("offline").GetString();
                                offlineParts=desk.TryGetProperty("off",out var off)?off:default;
                                var greeting=desk.GetProperty("online").GetString()!;
                                await AnnounceShift(desk.TryGetProperty("on",out var on)?RenderVariant("online",greeting,on):greeting,true,4000);
                            }else DesktopTrace.Log("ERROR","Discord","Classic desk announcements could not be loaded. Chat is still available.");
                        }
                        break;
                    case "Disconnect":
                        await EndShift(4000);
                        connected=false;status="Disconnected";CloseWorker();break;
                    case "Send":
                        var channel=input.GetProperty("channelId").GetString()!;
                        if(channel=="webhook"){
                            if(input.TryGetProperty("attachments",out _)||input.TryGetProperty("embed",out var blocked)&&blocked.ValueKind!=JsonValueKind.Null)
                                throw new Notice("Choose a connected bot channel for embeds and file uploads.");
                            await SendWebhook(ManualText(input,false));
                            break;
                        }
                        if(!connected||!Routes(account.settings).Any(r=>r.id==channel))
                            throw new Notice("The Discord channel changed. Check the destination before sending.");
                        var (manual,files)=await Task.Run(()=>ManualEmbed(input),shutdown);
                        if(generation!=page||disposed||draining||disconnectRequested||!connected)
                            throw new Notice("The Discord session changed. Check the bot connection before sending.");
                        await Send(channel,ManualText(input,manual!=null),manual,uploads:files);
                        break;
                    case "Outbox":
                        if(!outbox.TryPeek(out var queued))return;
                        if(!NoticeAllowed(queued)){
                            outbox.Dequeue();
                            DesktopTrace.Log("DEBUG",area,"Queued notice failed the current destination, route or profile revision check.");
                            DesktopTrace.Log("CONTEXT",area,"Discord settings changed. ECC discarded the old notice without sending it.");
                            DesktopTrace.Log("PERF",area,"Queued notice permission check",watch.Elapsed.TotalMilliseconds);
                            return;
                        }
                        if(queued.channel=="webhook"){
                            bool checkDestination=queued.botChannels is {Length:>0};
                            if(Environment.TickCount64<webhookRetry||checkDestination&&resolvingWebhook){
                                outbox.Enqueue(outbox.Dequeue());return;
                            }
                            outbox.Dequeue();
                            if(checkDestination){
                                if(queued.botChannels!.Contains(webhookChannelId))return;
                                if(webhookChannelId.Length==0){
                                    DesktopTrace.Log("ERROR",area,"Skipped a second lifecycle post because the webhook destination could not be checked against the bot channels. Review webhook access.");
                                    return;
                                }
                            }
                            if(queued.grant is {Destination:""} approval&&webhookChannelId.Length>0)
                                queued=queued with {grant=approval with {Destination=webhookChannelId}};
                            try{await SendWebhook(queued.text);}
                            catch(Notice) when(Environment.TickCount64<webhookRetry){
                                if(QueueDelivery(queued))
                                    DesktopTrace.Log("CONTEXT",area,"Webhook rate limited. Delivery deferred.");
                            }
                            break;
                        }
                        if(!connected||disconnectRequested)return;
                        if(Environment.TickCount64<retryAt){outbox.Enqueue(outbox.Dequeue());return;}
                        outbox.Dequeue();
                        try{await Send(queued.channel,queued.text,queued.embed);}
                        catch(Notice ex) when(connected&&ex.SafeToRetry){
                            if(QueueDelivery(queued))
                                DesktopTrace.Log("CONTEXT",area,"Bot rate limited. Delivery deferred.");
                        }
                        changed=true;
                        break;
                    case "Poll":
                        if(!connected)return;
                        var routes=Routes(account.settings);
                        pollingRoute=routeIndex+1;
                        var route=routes[routeIndex];
                        routeIndex=(routeIndex+1)%routes.Length;
                        nextPoll=Environment.TickCount64+Math.Max(750,DesktopPreferences.DiscordPollMs/routes.Length);
                        var batch=await PollWithSettings(route.id);
                        if(failedPolls.Remove(pollingRoute))
                            DesktopTrace.Log("DEBUG",area,$"Polling recovered for configured channel {pollingRoute}.");
                        status=ListenerStatus();
                        foreach(var row in batch.GetProperty("messages").EnumerateArray())changed|=Add(row);
                        if(newRows.Count>0)
                            DesktopTrace.Log("CONTEXT",area,$"Received {newRows.Count} new chat rows for configured channel {pollingRoute}. Message content omitted.");
                        pollingRoute=0;
                        if(changed)await PushChanges(generation);
                        foreach(var action in batch.GetProperty("actions").EnumerateArray().Take(10)){
                            if(draining||disposed||disconnectRequested||shutdown.IsCancellationRequested)break;
                            var kind=action.GetProperty("kind").GetString();
                            if(action.TryGetProperty("channelId",out var origin)&&origin.GetString()!=route.id)continue;
                            var card=action.TryGetProperty("embed",out var rich)?rich.Deserialize<Embed>():null;
                            if(kind=="ai"&&route.replies){
                                StartAiReply(route.id,action,card);
                                continue;
                            }
                            string text;
                            if(kind=="reply"){
                                text=action.GetProperty("text").GetString()!;
                                if(action.TryGetProperty("template",out var marker))text=RenderReply(marker.GetString()!,text);
                            }
                            else if(kind=="command"&&route.commands){
                                var prefix=action.GetProperty("prefix").GetString()!;
                                var name=action.GetProperty("command").GetString()!;
                                if(!account.settings.commandsEnabled||!account.settings.prefixes.Contains(prefix)||!Applies(route,prefix)||!account.settings.allowedCommands.Contains(name)||
                                   !account.revisions.TryGetValue(prefix,out var revision))continue;
                                // Send the existing RECEIVED response while the server worker runs.
                                // Wait for its receipt before the next use of the Discord pipe.
                                var message=ClaimCommand(action,route.id);
                                if(message==null)continue;
                                var ui=TaskScheduler.FromCurrentSynchronizationContext();
                                Task ack=Task.CompletedTask;
                                text=await command(prefix,name,revision,message,content=>{
                                    ack=Task.Factory.StartNew(async ()=>{
                                        if(connected&&!disconnectRequested&&!disposed){
                                            await Send(route.id,RenderReply("received_"+name,content,prefix,name,message.Requester),null);
                                            await PushChanges(generation);
                                        }
                                    },shutdown,TaskCreationOptions.None,ui).Unwrap();
                                });
                                try{await ack;}
                                catch(Notice){DesktopTrace.Log("ERROR",area,"Acknowledgment failed. Sending the final outcome independently.");}
                            }else continue;
                            if(disposed||disconnectRequested||shutdown.IsCancellationRequested)break;
                            if(!connected){DesktopTrace.Log("ERROR",area,"Final delivery blocked after bot disconnect.");break;}
                            try{await Send(route.id,text,card);}
                            catch(Notice ex) when(connected&&ex.SafeToRetry){
                                if(QueueDelivery(route.id,text,card))
                                    DesktopTrace.Log("CONTEXT",area,"Final response queued during a Discord rate limit.");
                                break;
                            }
                            DesktopTrace.Log("CONTEXT","Discord","Delivered an automated response. Message content omitted.");
                            changed=true;
                        }
                        break;
                }
            }catch(Notice ex){error=ex.Message;}
            catch(InvalidDataException ex) when(op is "Save" or "Send"){error=ex.Message;}
            catch(Exception ex){
                error=loaded?"Discord request interrupted. Verify settings and channel access before retrying.":"Could not open local bot settings. Use the original Windows account or restore the settings file.";
                if(poll||op is "Connect" or "Send"){connected=false;CloseWorker();}
                DesktopTrace.Log("ERROR",area,"Request failed ("+ex.GetType().Name+").");
            }
            if(error!=null){
                if(poll||op=="Connect" || !connected && op=="Send")status=error;
                if(connected&&pollingRoute!=0){
                    failedPolls[pollingRoute]=error;
                    status=ListenerStatus();
                }
                if(op=="Outbox")DesktopTrace.Log("ERROR",area,"Queued delivery unconfirmed. No automatic resend.");
                if(!poll||before!=status)DesktopTrace.Log("ERROR",area,"Bot request failed. Review bot status and channel permissions.");
                if(!connected)CloseWorker();
            }
            if(before!=status)DesktopTrace.Log("CONTEXT",area,connected?"Bot status changed while connected.":"Bot status changed while disconnected.");
            if(poll){
                if(newRows.Count>0||before!=status)await PushChanges(generation);
            }else if(op=="Send"&&input.TryGetProperty("knownRevision",out var known)&&
                     known.ValueKind==JsonValueKind.String&&known.GetString()==settingsRevision){
                // Only a client already holding this exact settings snapshot can
                // merge a receipt. Always answer, including rejections and webhooks.
                await PushChanges(generation,id,error);
            }else if(!disposed&&page==generation){
                var webhookId=string.IsNullOrEmpty(account.webhook)?"":new Uri(account.webhook).Segments[3].TrimEnd('/');
                var snapshot=new {connected,botName,botId,status,channelNames,webhookChannelId,webhookId,hasToken=account.token.Length!=0,hasWebhook=!string.IsNullOrEmpty(account.webhook),account.webhookNotices,settingsRevision,settings=account.settings,messages};
                var json=await Task.Run(()=>JsonSerializer.Serialize(new {type="discord.state",requestId=poll?(int?)null:id,error,result=snapshot}));
                if(page==generation)post!(json);
                if(connected&&aiTestHandler==null&&(op=="Connect"&&before!=status||op=="Save"&&error==null&&channelNames.Count==0&&!resolvingWebhook))_=ResolveChannelNames(account,session);
            }
        }finally{
            if(!poll||changed||Environment.TickCount64-lastPerf>30000){
                DesktopTrace.Log("PERF",area,"Bot worker and response processing",watch.Elapsed.TotalMilliseconds);
                if(poll)lastPerf=Environment.TickCount64;
            }
            gate.Release();
        }
        if(op=="Get"&&loaded&&!startupChecked&&page==generation&&!disposed&&!draining){
            startupChecked=true;
            if(!connected&&!disconnectRequested&&account.settings.connectOnStartup&&account.token.Length>0){
                DesktopTrace.Log("CONTEXT","Discord","Starting the configured bot after loading protected settings.");
                await Handle("Connect",default,0,generation);
            }
        }
    }
    private async Task PushChanges(int generation,int? requestId=null,string? error=null){
        if(disposed||page!=generation)return;
        var delta=new {type="discord.delta",requestId,error,connected,status,messages=newRows.ToArray()};
        newRows.Clear();
        var json=await Task.Run(()=>JsonSerializer.Serialize(delta));
        if(page==generation)post!(json);
    }
    private bool Add(JsonElement row){
        string id=row.GetProperty("id").GetString()!;
        var idChannel=row.GetProperty("channelId").GetString();
        bool Same(JsonElement m)=>m.GetProperty("channelId").GetString()==idChannel;
        if(messages.Any(m=>m.GetProperty("id").GetString()==id&&Same(m)))return false;
        messages.Add(row.Clone());
        newRows.Add(messages[^1]);
        if(messages.Count(Same)>100)messages.RemoveAt(messages.FindIndex(Same));
        return true;
    }
    private static (Embed?,Dictionary<string,byte[]>?) ManualEmbed(JsonElement input){
        Embed? card;
        try{card=input.TryGetProperty("embed",out var value)?value.Deserialize<Embed>():null;}
        catch(JsonException){throw new Notice("Check the embed fields and media selections.");}
        ValidateEmbed(card,manual:true);
        var files=new Dictionary<string,byte[]>();
        if(input.TryGetProperty("attachments",out var attachments)){
            if(attachments.ValueKind!=JsonValueKind.Object||card==null)
                throw new Notice("Choose an embed and select the files again.");
            foreach(var part in attachments.EnumerateObject()){
                var slot=part.Name;
                if(slot is not ("thumbnail" or "image")||files.ContainsKey(slot)||
                   (slot=="thumbnail"?card.thumbnail:card.image)!="upload")
                    throw new Notice("Remove unexpected or duplicate uploads and select the files again.");
                if(part.Value.ValueKind!=JsonValueKind.String||!part.Value.TryGetBytesFromBase64(out var bytes)||
                   bytes.Length is <24 or >2097152||!ValidImage(bytes))
                    throw new Notice($"Choose a valid PNG or JPEG for the {slot}, up to 2 MiB and 4096 × 4096 pixels.");
                files.Add(slot,bytes);
            }
        }
        if(card?.thumbnail=="upload"&&!files.ContainsKey("thumbnail")||card?.image=="upload"&&!files.ContainsKey("image"))
            throw new Notice("An upload is missing. Select the file again.");
        return (card,files.Count==0?null:files);
    }
    // Bound decoded dimensions before invoking the Windows image decoder. Never
    // accept a path, client MIME type or client filename as an attachment.
    private static bool ValidImage(byte[] bytes){
        ReadOnlySpan<byte> data=bytes;
        ReadOnlySpan<byte> png=[0x89,0x50,0x4e,0x47,13,10,26,10];
        if(data.StartsWith(png)&&data[12..16].SequenceEqual("IHDR"u8)){
            if(BinaryPrimitives.ReadUInt32BigEndian(data[16..]) is 0 or >4096||
               BinaryPrimitives.ReadUInt32BigEndian(data[20..]) is 0 or >4096||
               !data[^8..^4].SequenceEqual("IEND"u8))return false;
        }else if(data[0]==0xff&&data[1]==0xd8&&data[^2]==0xff&&data[^1]==0xd9){
            int offset=2;
            while(true){
                if(offset>=data.Length||data[offset]!=0xff)return false;
                while(offset<data.Length&&data[offset]==0xff)offset++;
                if(offset+3>data.Length)return false;
                byte marker=data[offset++];
                int length=BinaryPrimitives.ReadUInt16BigEndian(data[offset..]);
                if(length<2||offset+length>data.Length)return false;
                if(marker is 0xc0 or 0xc1 or 0xc2){
                    if(length<8||BinaryPrimitives.ReadUInt16BigEndian(data[(offset+3)..]) is 0 or >4096||
                       BinaryPrimitives.ReadUInt16BigEndian(data[(offset+5)..]) is 0 or >4096)return false;
                    break;
                }
                if(marker is >=0xc0 and <=0xcf and not 0xc4 or 0xda)return false;
                offset+=length;
            }
        }else return false;
        try{
            using var stream=new MemoryStream(bytes,false);
            using var decoded=System.Drawing.Image.FromStream(stream,false,true);
            return decoded.Width<=4096&&decoded.Height<=4096;
        }catch(Exception){return false;}
    }
    private static string ManualText(JsonElement input,bool hasEmbed){
        var text=(input.GetProperty("text").GetString()??"").Trim();
        while(text.StartsWith("[BOT]",StringComparison.OrdinalIgnoreCase))text=text[5..].TrimStart();
        if(text.Length==0&&!hasEmbed)throw new Notice("Enter a message after [BOT].");
        if(text.Length>1994)throw new Notice("Use up to 1,994 characters after the [BOT] marker.");
        return text.Length==0?"[BOT]":"[BOT] "+text;
    }
    // The existing gate pauses polling. Only the active channel owns a poll
    // loop. Its replacement checks access and reads history without posting.
    private async Task ApplySettings(JsonElement input){
        var next=await Task.Run(()=>PrepareSettings(input),shutdown);
        var ids=Routes(next.settings).Select(r=>r.id).ToArray();
        bool reload=connected&&(next.token!=account.token||next.settings.channelId!=account.settings.channelId||
            !ids.SequenceEqual(Routes(account.settings).Select(r=>r.id)));
        void CheckQueue(){
            if((reload&&aiStop!=null)||outbox.Any(q=>q.channel=="webhook"?next.webhook!=account.webhook:
                next.token!=account.token||!ids.Contains(q.channel)))
                throw new Notice("A delivery is pending for a changed destination. Wait for delivery and save again.");
        }
        CheckQueue();
        var catalog=connected?await Task.Run(()=>CommandCatalog(next),shutdown):null;
        using var candidate=reload?new DiscordChannel(root,dataRoot,shutdown,command,null):null;
        if(candidate!=null){
            if(next.token.Length<16)throw new Notice("Disconnect before clearing the active bot token.");
            if(Environment.TickCount64<retryAt)throw new Notice("Wait for Discord's retry interval before changing connections.");
            DesktopTrace.Log("DEBUG","Discord","Validating replacement bot and channel access while polling is paused.");
            try{
                var info=await candidate.Exchange(new {action="Connect",token=next.token,channelId=next.settings.channelId,
                    channelIds=ids,validateAll=true,shifts=Routes(next.settings).Any(r=>r.id==next.settings.channelId&&r.notices)});
                candidate.botName=info.GetProperty("botName").GetString()!;
                candidate.botId=info.GetProperty("botId").GetString()!;
                foreach(var row in info.GetProperty("messages").EnumerateArray())candidate.Add(row);
                // A replacement fetches only the newest page. Retain older rows
                // for still-authorized destinations under the same credentials.
                if(next.token==account.token&&botId==candidate.botId){
                    var merged=await Task.Run(()=>messages.Where(m=>ids.Contains(m.GetProperty("channelId").GetString()))
                        .Concat(candidate.messages)
                        .GroupBy(m=>m.GetProperty("channelId").GetString())
                        .SelectMany(rows=>rows.GroupBy(m=>m.GetProperty("id").GetString()).Select(group=>group.Last())
                            .OrderBy(m=>m.GetProperty("time").GetInt64()).TakeLast(100))
                        .OrderBy(m=>m.GetProperty("time").GetInt64()).ToArray(),shutdown);
                    candidate.messages.Clear();
                    candidate.messages.AddRange(merged);
                }
                if(info.TryGetProperty("shifts",out var desk)&&desk.ValueKind==JsonValueKind.Object){
                    candidate.offShift=desk.GetProperty("offline").GetString();
                    candidate.offlineParts=desk.TryGetProperty("off",out var off)?off:default;
                }
            }catch(Exception ex){
                if(ex is Notice {SafeToRetry:true})retryAt=Math.Max(retryAt,candidate.retryAt);
                throw new Notice("Could not verify the new bot and channels. The previous connection and settings are unchanged.");
            }
        }
        var (temp,path)=await Task.Run(()=>StageAccount(next),shutdown);
        try{
            shutdown.ThrowIfCancellationRequested();
            if(disposed||draining||connected&&disconnectRequested)throw new Notice("Discord is closing. Settings unchanged.");
            // Game notices can arrive during validation. Recheck immediately
            // before the atomic file replacement and worker swap on the UI thread.
            CheckQueue();
            bool refreshNames=reload||!connected||next.webhook!=account.webhook;
            CommitAccount(next,temp,path,keepChat:connected&&!reload);
            commandSettings=catalog;
            if(refreshNames){channelNames=new();webhookChannelId="";resolvingWebhook=false;}
            if(candidate!=null){
                (process,candidate.process)=(candidate.process,process);
                botName=candidate.botName;botId=candidate.botId;
                offShift=candidate.offShift;offlineParts=candidate.offlineParts;
                messages.AddRange(candidate.messages);
                session++;pollSettings=null;routeIndex=0;nextPoll=0;
                failedPolls.Clear();status="Connected";
                DesktopTrace.Log("CONTEXT","Discord","Switched the listener once. Preserved pending deliveries and skipped repeat shift announcements.");
            }else if(!connected){botName=botId="";status="Disconnected";}
        }finally{if(File.Exists(temp))File.Delete(temp);}
    }
    private async Task Send(string channelId,string text,Embed? embed,int timeoutMs=30000,Dictionary<string,byte[]>? uploads=null){
        var reply=await Exchange(new {action="Send",channelId,text,embed,uploads},timeoutMs,uploads!=null);
        Add(reply.GetProperty("message"));
        DesktopTrace.Log("CONTEXT","Discord","Discord confirmed delivery to the configured channel.");
    }
    private async Task<JsonElement> Exchange(object request,int timeoutMs=30000,bool uploading=false){
        if(Environment.TickCount64<retryAt)throw new Notice("Discord requested a pause. Wait before trying again.",safeToRetry:true);
        var response=await Task.Run(async ()=>{
            using var timeout=CancellationTokenSource.CreateLinkedTokenSource(shutdown);
            timeout.CancelAfter(timeoutMs);
            if(process==null){
                var start=new ProcessStartInfo(Path.Combine(Environment.SystemDirectory,@"WindowsPowerShell\v1.0\powershell.exe")){
                    UseShellExecute=false,CreateNoWindow=true,WorkingDirectory=dataRoot,
                    RedirectStandardInput=true,RedirectStandardOutput=true,RedirectStandardError=true,
                    StandardInputEncoding=new UTF8Encoding(false),StandardOutputEncoding=Encoding.UTF8
                };
                start.Environment.Remove("PSModulePath");
                foreach(var arg in new[]{"-NoLogo","-NoProfile","-NonInteractive","-ExecutionPolicy","Bypass","-File",
                    Path.Combine(root,"Desktop","DiscordBridge.ps1")})start.ArgumentList.Add(arg);
                lock(messages){
                    if(disposed)throw new OperationCanceledException();
                    process=Process.Start(start)??throw new IOException();
                    _=process.StandardError.BaseStream.CopyToAsync(Stream.Null);
                }
            }
            var worker=process!;
            await worker.StandardInput.WriteLineAsync(JsonSerializer.Serialize(request).AsMemory(),timeout.Token);
            string json=await worker.StandardOutput.ReadLineAsync(timeout.Token)??throw new EndOfStreamException();
            return JsonSerializer.Deserialize<JsonElement>(json);
        },shutdown);
        DesktopTrace.Spans(response,"DiscordBridge.ps1",true);
        if(!response.GetProperty("ok").GetBoolean()){
            int code=response.TryGetProperty("statusCode",out var statusCode)&&statusCode.TryGetInt32(out var n)?n:0;
            // Missing Attach Files can coexist with valid text and poll permissions.
            if(code==401||(code==404||code==403&&!uploading)&&Routes(account.settings).Length==1)connected=false;
            if(response.TryGetProperty("retryAfterMs",out var delay)&&delay.TryGetInt64(out var ms))
                retryAt=Environment.TickCount64+Math.Clamp(ms,1000,86400000);
            // A timeout or unreadable receipt can follow a successful POST. The
            // worker's backoff protects the next request, never replays that POST.
            throw new Notice(response.GetProperty("error").GetString()!,safeToRetry:code==429);
        }
        return response;
    }
    private void CloseWorker(){
        pollSettings=null;
        resolvingWebhook=false;
        offShift=null;
        session++;
        failedPolls.Clear();
        int discarded=0;
        for(int i=outbox.Count;i>0;i--){
            var item=outbox.Dequeue();
            if(item.channel=="webhook"&&!disposed&&!shutdown.IsCancellationRequested)outbox.Enqueue(item);
            else discarded++;
        }
        if(discarded>0)DesktopTrace.Log("ERROR","Discord",$"Worker closed with {discarded} queued deliveries unsent.");
        aiStop?.Cancel();
        lock(messages){
            if(process==null)return;
            var closing=process;
            process=null;
            _=Task.Run(()=>{
                using(closing){
                    try{
                        if(!closing.HasExited){
                            closing.Kill(true);
                            if(!closing.WaitForExit(3000))throw new TimeoutException();
                        }
                        DesktopTrace.Log("CONTEXT","Discord","Bot worker exit confirmed.");
                    }catch(Exception){DesktopTrace.Log("ERROR","Discord","Could not confirm bot worker shutdown.");}
                }
            });
        }
    }
    public void Dispose(){disposed=true;connected=false;CloseWorker();aiClient.Dispose();webhookClient.Dispose();}
}
