using System.Drawing.Imaging;
using System.Net.Http;
using System.Text.Json;

namespace Ecc.Desktop;
internal sealed partial class DiscordChannel
{
    private sealed class Offline:HttpMessageHandler {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request,CancellationToken token)=>throw new Exception("Unexpected network call");
    }
    private sealed class WebhookCapture:HttpMessageHandler {
        public readonly List<string> Posts=[];
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request,CancellationToken token){
            using var body=JsonDocument.Parse(await request.Content!.ReadAsStringAsync(token));
            Posts.Add(body.RootElement.GetProperty("content").GetString()!);
            return new HttpResponseMessage(System.Net.HttpStatusCode.OK){Content=new StringContent("{\"id\":\"200000000000000003\"}")};
        }
    }
    public static async Task Main(string[] args){
        string path=args.Single();
        const string channel="200000000000000002",token="SYNTHETIC-UPLOAD-FIXTURE",draft="private fixture draft";
        static byte[] Picture(ImageFormat format){
            using var stream=new MemoryStream();
            using var bmp=new Bitmap(32,32);
            bmp.SetPixel(5,4,Color.Blue);
            bmp.Save(stream,format);
            return stream.ToArray();
        }
        var png=Picture(ImageFormat.Png);
        var jpg=Picture(ImageFormat.Jpeg);
        byte[] MaxJpeg(byte tag){
            // Add legal JPEG comment segments up to the exact per-file limit.
            using var stream=new MemoryStream();
            stream.Write(jpg,0,2);
            int remaining=2097152-jpg.Length;
            while(remaining>0){
                int size=Math.Min(remaining,65000);
                stream.Write([0xff,0xfe,(byte)((size-2)>>8),(byte)(size-2),tag]);
                stream.Write(new byte[size-5]);
                remaining-=size;
            }
            stream.Write(jpg,2,jpg.Length-2);
            return stream.ToArray();
        }
        static Embed Card(string thumb="",string image="")=>new("title","description","#123456","end",image,thumb,[new("key","value",true)]);
        static void Require(bool ok,string why){if(!ok)throw new Exception(why);}
        using(var trace=new DesktopTrace(path,true))
        using(var worker=new DiscordChannel(path,path,CancellationToken.None,(_,_,_,_,_)=>throw new Exception("No commands"),new Offline())){
            worker.loaded=true;
            worker.account=new(new Settings(channel,"!",false,[],[],[],[]),token,new());
            string reply="";
            worker.post=json=>reply=json;
            await worker.Handle("Connect",default,1,0);
            Require(worker.connected,"Synthetic connection failed");
            int number=0;
            async Task Try(Embed card,object? files,string? layout,string? error=null,string destination=channel,string text=draft,string? known="current",bool staleWrite=false){
                reply="";
                var request=new Dictionary<string,object>{{"channelId",destination},{"text",text},{"embed",card}};
                if(known!=null)request.Add("knownRevision",known=="current"?worker.settingsRevision:known);
                if(staleWrite)request.Add("expectedRevision","stale");
                if(files!=null)request.Add("attachments",files);
                var input=JsonSerializer.SerializeToElement(request);
                await worker.Handle("Send",input,2,0);
                using var doc=JsonDocument.Parse(reply);
                var result=doc.RootElement;
                Require(result.GetProperty("requestId").GetInt32()==2,"Lost request ID");
                if(known=="current"){
                    Require(result.GetProperty("type").GetString()=="discord.delta"&&!result.TryGetProperty("result",out _)&&
                        !result.TryGetProperty("settings",out _)&&worker.newRows.Count==0,"Missing compact receipt");
                    var delta=result.GetProperty("messages");
                    Require(delta.GetArrayLength()==(error==null?1:0),"Unexpected echo count");
                    if(error==null)Require(delta[0].GetProperty("id").GetString()==worker.messages.Last().GetProperty("id").GetString(),"Wrong echo");
                }else{
                    Require(result.GetProperty("type").GetString()=="discord.state"&&
                        result.GetProperty("result").GetProperty("settingsRevision").GetString()==worker.settingsRevision&&
                        result.GetProperty("result").GetProperty("messages").GetArrayLength()==worker.messages.Count&&
                        result.GetProperty("result").GetProperty("settings").GetProperty("channelId").GetString()==channel,"Lost snapshot");
                }
                var reason=doc.RootElement.GetProperty("error").GetString();
                Require(!reply.Contains(token)&&!reply.Contains(Convert.ToBase64String(png))&&!reply.Contains("base64"),"Content escaped into UI state");
                if(error==null){
                    Require(reason==null,"Unexpected send error "+reason);
                    var row=worker.messages.Last();
                    Require(row.GetProperty("id").GetString()==(++number).ToString(),"Extra delivery");
                    Require(row.GetProperty("author").GetString()==layout,"Part order or slot mismatch for "+layout);
                }else Require(reason?.Contains(error,StringComparison.OrdinalIgnoreCase)==true,"Expected "+error+", got "+reason);
                Require(worker.messages.Count==number&&worker.outbox.Count==0,"Unexpected history or retry");
            }
            await Try(Card("upload"),new {thumbnail=png},null,"destination","300000000000000003");
            await Try(Card("upload"),new {thumbnail=png},null,"bot channel","webhook");
            await Try(Card("upload"),null,null,"missing");
            await Try(Card("patch"),new {thumbnail=png},null,"unexpected");
            await Try(Card("upload"),new {thumbnail="C:/private/path.png"},null,"valid PNG");
            await Try(Card("upload"),new {thumbnail=new byte[2097153]},null,"valid PNG");
            await Try(Card("upload"),new {thumbnail=png[..24]},null,"valid PNG");
            var wide=png.ToArray();
            wide[19]=0;wide[18]=17;
            await Try(Card("upload"),new {thumbnail=wide},null,"valid PNG");
            await Try(Card("upload"),new {thumbnail=jpg[..32]},null,"valid PNG");
            await Try(Card("attachment://foo.png"),null,null,"image links");
            try{ValidateEmbed(Card("upload"));throw new Exception("Saved upload accepted");}catch(InvalidDataException){}
            ValidateEmbed(Card("patch","https://example.invalid/legacy.png"));
            Console.WriteLine("PASS - host validation, destination, saved-reply boundaries");
            await Try(Card(),null,"||",known:null);
            await Try(Card(),null,"||",known:"stale");
            await Try(Card(),null,null,"settings changed",known:"stale",staleWrite:true);
            await Try(Card(),null,null,"settings changed",staleWrite:true);
            await Try(Card(),null,"||");
            Console.WriteLine("PASS - matching, missing and stale revisions, error receipts and single echoes");
            await Try(Card("patch","patch"),null,"patchy.png|attachment://patchy.png|attachment://patchy.png");
            await Try(Card("upload"),new {thumbnail=png},"thumbnail.png|attachment://thumbnail.png|");
            await Try(Card("","upload"),new {image=jpg},"image.jpg||attachment://image.jpg");
            await Try(Card("upload","upload"),new {thumbnail=png,image=jpg},"thumbnail.png,image.jpg|attachment://thumbnail.png|attachment://image.jpg");
            await Try(Card("upload","upload"),new {thumbnail=jpg,image=jpg},"thumbnail.jpg|attachment://thumbnail.jpg|attachment://thumbnail.jpg");
            await Try(Card("upload","patch"),new {thumbnail=jpg},"patchy.png,thumbnail.jpg|attachment://thumbnail.jpg|attachment://patchy.png");
            await Try(Card("patch","upload"),new {image=png},"patchy.png,image.png|attachment://patchy.png|attachment://image.png");
            await Try(Card("upload","upload"),new {thumbnail=MaxJpeg(1),image=MaxJpeg(2)},"thumbnail.jpg,image.jpg|attachment://thumbnail.jpg|attachment://image.jpg");
            Console.WriteLine("PASS - single deliveries, no media, both slots, Patch, mixed, deduplication, multipart bytes");
            var marked=JsonSerializer.SerializeToElement(new {text=" [BOT] [bot] "+new string('x',1994)});
            Require(ManualText(marked,false)=="[BOT] "+new string('x',1994),"Marker or limit");
            try{ManualText(JsonSerializer.SerializeToElement(new {text=new string('x',1995)}),false);throw new Exception("Too long");}catch(Notice){}
            var sink=new WebhookCapture();
            using(var client=new HttpClient(sink)){
                worker.account=worker.account with {webhook="https://discord.com/api/webhooks/200000000000000002/SYNTHETIC-HOOK-ONLY"};
                await worker.SendWebhook(ManualText(marked,false),client);
                await worker.SendWebhook("automatic",client);
                Require(sink.Posts.SequenceEqual(new[]{"[BOT] "+new string('x',1994),"automatic"}),"Duplicate or unmarked webhook");
                worker.account=worker.account with {webhook=""};
            }
            var old=worker.process;
            var revision=worker.settingsRevision;
            async Task Change(string tokenValue,string nextId){
                var settings=worker.account.settings with {channelId=nextId};
                await worker.Handle("Save",JsonSerializer.SerializeToElement(new {settings,token=tokenValue,revisions=new {}}),4,0);
            }
            const string targetId="200000000000000003";
            await Change("SYNTHETIC-REJECTED-TOKEN",targetId);
            Require(worker.connected&&worker.process==old&&worker.settingsRevision==revision&&reply.Contains("previous connection"),"Failed replacement lost session "+JsonDocument.Parse(reply).RootElement.GetProperty("error"));
            worker.retryAt=0;
            await Try(Card(),null,"||",text:"[BOT] [BOT] once");
            await Try(Card("upload"),new {thumbnail=png},null,"did not confirm the artwork",text:"stripped");
            await Try(Card("upload"),new {thumbnail=png},null,"Attach Files",text:"deny");
            Require(worker.connected,"Upload rejection interrupted text chat");
            worker.retryAt=0;
            worker.QueueDelivery(channel,"pending");
            await Change(token,targetId);
            Require(worker.process==old&&reply.Contains("pending")&&worker.outbox.Count==1,"Lost pending bot notification");
            worker.outbox.Dequeue();
            worker.QueueDelivery("webhook","pending");
            var generation=worker.session;
            await Change(token,targetId);
            Require(worker.connected&&worker.process!=old&&worker.session==generation+1&&worker.account.settings.channelId==targetId&&worker.outbox.Count==1,"Bad reload "+JsonDocument.Parse(reply).RootElement.GetProperty("error"));
            await Change(token,targetId);
            Require(worker.session==generation+1,"Duplicate reload");
            worker.outbox.Dequeue();
            await Change(token,channel);
            Console.WriteLine("PASS - bot and webhook marker, limit, failed candidate, preserved queue, single connection switch");
            var a=new Rule(Guid.NewGuid().ToString(),true,"one","exact",draft,15);
            var b=new Rule(Guid.NewGuid().ToString(),false,"two","contains","second",60,channel,false,Card("patch"),"tips",[channel]);
            worker.account=worker.account with {
                settings=worker.account.settings with {replies=[a,b],aiInstructions="hidden instruction"},
                webhook="https://discord.com/api/webhooks/123456789012345678/private-webhook-fixture"
            };
            var export=Path.Combine(path,"Selected.json");
            async Task Export(string[] ids,string? target,bool saved,bool failure,bool pick=true,bool race=false){
                reply="";
                var input=JsonSerializer.SerializeToElement(new {expectedRevision=worker.settingsRevision,ids});
                bool opened=false,unlocked=false;
                await worker.ExportReplies(input,3,0,()=>{
                    opened=true;
                    unlocked=worker.gate.CurrentCount==1;
                    if(race)worker.settingsRevision=Guid.NewGuid().ToString("N");
                    return target;
                });
                Require(opened==pick&&(!opened||unlocked),"Export picker interrupted polling or opened unexpectedly");
                using var response=JsonDocument.Parse(reply);
                var packet=response.RootElement;
                Require(packet.GetProperty("requestId").GetInt32()==3&&packet.GetProperty("result").GetProperty("saved").GetBoolean()==saved&&
                    (packet.GetProperty("error").ValueKind==JsonValueKind.String)==failure&&!packet.TryGetProperty("type",out _)&&
                    !reply.Contains(draft)&&!reply.Contains(path)&&reply.Length<400,"Bad export receipt");
            }
            await Export([Guid.NewGuid().ToString()],export,false,true,pick:false);
            await Export([b.id,b.id],export,false,true,pick:false);
            await Export([],null,false,false);
            await Export([],export,false,true,race:true);
            Require(!File.Exists(export),"Stale export saved");
            await Export([b.id],export,true,false);
            var selected=File.ReadAllText(export);
            Require(selected==JsonSerializer.Serialize(new {format="ecc-replies-v1",rules=new[]{b}}),"Wrong selection or settings leaked");
            await Export([],export,false,true);
            Require(File.ReadAllText(export)==selected,"Overwrote existing file");
            var all=Path.Combine(path,"All.json");
            await Export([],all,true,false);
            Require(File.ReadAllText(all)==JsonSerializer.Serialize(new {format="ecc-replies-v1",rules=new[]{a,b}}),"Wrong all-rules export");
            await Export([],Path.Combine(path,"Config","invalid.json"),false,true);
            await Export([],Path.Combine(path,"invalid.txt"),false,true);
            worker.account=worker.account with {settings=worker.account.settings with {replies=[b with {response=token}]}};
            await Export([],Path.Combine(path,"invalid.json"),false,true);
            Require(!Directory.GetFiles(path,"invalid.*",SearchOption.AllDirectories).Any()&&!Directory.GetFiles(path,".ecc-export-*").Any(),"Export residue");
            Console.WriteLine("PASS - headless reply selection, all, revision race, cancellation, privacy, no overwrite and unlocked picker");
        }
        var logs=Directory.GetFiles(Path.Combine(path,"Logs","Desktop"),"*.log",SearchOption.AllDirectories);
        var journal=string.Join("\n",logs.Select(File.ReadAllText));
        foreach(var level in new[]{"DEBUG","CONTEXT","ERROR","PERF"}){
            Require(journal.Contains($"[{level}] Discord"),"Missing "+level);
            Require(journal.Contains($"[{level}] Discord · Export replies"),"Missing export "+level);
        }
        Require(!journal.Contains(token)&&!journal.Contains(draft)&&!journal.Contains(Convert.ToBase64String(png)[..28])&&!journal.Contains("private/path"),"Leak into log");
        Console.WriteLine("PASS - permission refusal, no retry, four logging categories without payloads");
    }
}
