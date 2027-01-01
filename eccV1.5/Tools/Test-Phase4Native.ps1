# Isolated native WebView2 smoke window. Accounts also exercises a disposable config worker.
param([switch]$Gpu,[switch]$Matrix,[switch]$Baseline,[switch]$Accounts,[switch]$Concurrent,[switch]$ChartLoad,[switch]$ProfilePicker)
if($ProfilePicker){$Accounts=$true}
if($ChartLoad){$Concurrent=$true}
if($Concurrent){$Accounts=$true}
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
if($root.StartsWith('\') -or [IO.DriveInfo]::new($root.Substring(0,1)).DriveType -ne 'Fixed'){throw 'Local desktop only'}
Set-Location $root
$run=New-Item -Type Directory "Desktop/Host/obj/Phase4-$([guid]::NewGuid().ToString('N'))"
$work=[IO.Directory]::CreateDirectory("$run/Desktop/Host").FullName
Copy-Item Desktop/Ecc.Version.props "$run/Desktop"
New-Item -Type Directory "$run/Desktop/Web" | Out-Null
Copy-Item Desktop/Web/lan-users.* "$run/Desktop/Web"
Copy-Item Desktop/Host/*.cs,Desktop/Host/Ecc.UpdateFiles.txt $work
if($ProfilePicker){
    # Confine even a remembered shell folder to this single test root.
    $channel=Get-Content "$work/ProfileChannel.cs" -Raw
    $channel=$channel.Replace('var path=picker.FileName;', 'var path=picker.FileName;
            if(!StringComparer.OrdinalIgnoreCase.Equals(Path.GetDirectoryName(path),dataRoot))throw new Exception("Wrong test folder");')
    if(!$channel.Contains('Wrong test folder')){throw 'Missing picker test boundary'}
    Set-Content "$work/ProfileChannel.cs" $channel
}
if($Concurrent){
    Copy-Item Desktop/Web/remote.*,Desktop/Web/art.js,Desktop/Web/images.js,Desktop/Web/landscape.svg "$run/Desktop/Web"
    Copy-Item Desktop/Web/performance.js,Desktop/Web/performance.css,Desktop/Web/personalize.css,Desktop/Web/icons.js "$run/Desktop/Web"
    $lan=Get-Content "$work/LanConsole.cs" -Raw
    $lan=$lan.Replace('ip?.GetAddressBytes() is','IPAddress.Loopback.Equals(ip) && ip?.GetAddressBytes() is').Replace('[10,_,_,_] or','[127,0,0,1] or').Replace('n.NetworkInterfaceType is NetworkInterfaceType.Ethernet or NetworkInterfaceType.Wireless80211 or NetworkInterfaceType.GigabitEthernet','n.NetworkInterfaceType == NetworkInterfaceType.Loopback')
    $lan=$lan.Replace('o.Listen(nic.Address,Port','o.Listen(IPAddress.Loopback,Port')
    if(!$lan.Contains('o.Listen(IPAddress.Loopback,Port') -or $lan.Contains('o.Listen(nic.Address')){throw 'Loopback guard failed'}
    Set-Content "$work/LanConsole.cs" $lan
}
$proj=(Get-Content Desktop/Host/Ecc.Desktop.csproj -Raw).Replace('$(MSBuildProjectDirectory)\..\..\Requirements',"$root\Requirements").Replace('..\..\Modules',"$root\Modules")
Set-Content "$work/Ecc.Desktop.csproj" $proj
$s=Get-Content "$work/Program.cs" -Raw
$s=$s.Replace('string? screenshot = args.Length == 2 ? Path.GetFullPath(args[1]) : null;', 'if(args.Length!=2)throw new Exception();string? screenshot=Path.GetFullPath(args[1]);')
$s=$s.Replace('Path.Combine(root, "Desktop", "Web")','Path.Combine(Environment.GetEnvironmentVariable("ECC_WEB_SOURCE")!, "Desktop", "Web")').Replace('Path.Combine(root, "Requirements")','Path.Combine(Environment.GetEnvironmentVariable("ECC_SOURCE")!, "Requirements")').Replace('Path.Combine(root, "Config", "Branding"','Path.Combine(Environment.GetEnvironmentVariable("ECC_SOURCE")!, "Config", "Branding"')
$s=$s.Replace('await SmokeTest(screenshot, token);','await Phase4(token);')
$s=$s.Replace('deadline.CancelAfter(TimeSpan.FromSeconds(75))','deadline.CancelAfter(TimeSpan.FromSeconds(8))')
if(!$s.Contains('await Phase4(token)') -or !$s.Contains('if(args.Length!=2)throw')){throw 'Smoke injection failed'}
if($Accounts){
    if($Baseline){throw 'Use the current source for account tests'}
    $s=$s.Replace('core.Settings.IsWebMessageEnabled = screenshot == null;', 'core.Settings.IsWebMessageEnabled = true;')
}
Set-Content "$work/Program.cs" $s
Set-Content "$work/Measure.cs" @"
namespace Ecc.Desktop;
internal sealed partial class DesktopWindow {
    // Only match a dialog on this disposable WebView host's own UI thread.
    private static class PickerProbe {
        private delegate bool WindowVisitor(IntPtr window,IntPtr state);
        [System.Runtime.InteropServices.DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool EnumThreadWindows(uint id,WindowVisitor visit,IntPtr state);
        [System.Runtime.InteropServices.DllImport("user32.dll",CharSet=System.Runtime.InteropServices.CharSet.Unicode)]
        private static extern int GetWindowText(IntPtr handle,System.Text.StringBuilder text,int length);
        [System.Runtime.InteropServices.DllImport("user32.dll",CharSet=System.Runtime.InteropServices.CharSet.Unicode)]
        private static extern bool PostMessage(IntPtr handle,uint message,IntPtr command,IntPtr data);
        internal static bool Respond(bool accept){
            bool sent=false;
            EnumThreadWindows(GetCurrentThreadId(),(hwnd,_)=>{
                var title=new System.Text.StringBuilder(128);
                GetWindowText(hwnd,title,title.Capacity);
                if(title.ToString()=="Export profile template to a new file")
                    sent=PostMessage(hwnd,0x0111,accept?1:2,0);
                return !sent;
            },0);
            return sent;
        }
    }
    private async Task Phase4(CancellationToken token){
        var core=view.CoreWebView2;
        if(Environment.GetEnvironmentVariable("ECC_ACCOUNT_TEST")=="1"){
            if(File.Exists(Path.Combine(root,"Config","LanAccounts.json")))throw new Exception("Expected disposable root");
            AttachLan(core,new Uri(core.Source),token);
            await WaitForPage("typeof attachLanControls==='function' && typeof window.eccLanUsers==='function'",token);
            await core.ExecuteScriptAsync("""
                (async()=>{
                  attachLanControls(window.chrome.webview)
                  let frames=0, running=true
                  requestAnimationFrame(function tick(){if(running){frames++;requestAnimationFrame(tick)}})
                  try {
                    const before=await eccLanRequest('List')
                    if(before.users.length||before.running)throw Error()
                    for(const [username,role] of [['fixtureowner','Owner'],['fixtureguest','Observer']])
                      await eccLanRequest('Create','',{username,role,password:crypto.randomUUID(),profiles:role==='Owner'?[]:['MC']})
                    const after=await eccLanRequest('List')
                    window.accountPass=after.users.length===2&&!after.running&&frames>0
                  }catch{window.accountPass=false}finally{running=false}
                })()
                """);
            await WaitForPage("typeof window.accountPass==='boolean'",token);
            if(await core.ExecuteScriptAsync("window.accountPass")!="true")throw new Exception("Account fixture failed");
            using var workerLife=CancellationTokenSource.CreateLinkedTokenSource(token);
            var source=Environment.GetEnvironmentVariable("ECC_SOURCE")!;
            // Keep real game and Discord workers detached. Only the profile
            // channel is attached, with a local Server Control reservation.
            using var control=new ServerChannel(source,root,workerLife.Token);
            var worker=new ProfileChannel(source,root,workerLife.Token,control);
            string Export(object settings){
                var template=System.Text.Json.JsonSerializer.Serialize(new{format="ECC.Profile.v1",id="mc",prefix="MC",profile="Survival",settings});
                return ProfileChannel.ExportTemplate(System.Text.Json.JsonSerializer.SerializeToElement(new{template}));
            }
            if(!Export(new{port=25565,protocol="RCON",backup=true}).Contains("25565"))throw new Exception("Missing template settings");
            try{Export(new{password="fixture-only"});throw new Exception("Unexpected export");}catch(InvalidDataException){}
            try{Export(new{port="fixture-only"});throw new Exception("Unvalidated template value");}catch(InvalidDataException){}
            var game=Directory.CreateDirectory(Path.Combine(root,"test-game")).FullName;
            var file=Path.Combine(game,"server.properties");
            File.WriteAllText(file,"max-players=10\r\nrcon.password=fixture-only\r\n");
            var profile=Path.Combine(Directory.CreateDirectory(Path.Combine(root,"Profiles")).FullName,"MC.json");
            File.WriteAllText(profile,System.Text.Json.JsonSerializer.Serialize(new{Prefix="MC",KnownGame="Minecraft",FolderPath=game,ConfigRoot=game}));
            var profileRevision=Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(profile)));
            async Task<System.Text.Json.JsonElement> Call(string op,object args){
                var reply=await worker.BrowserConfig(op,System.Text.Json.JsonSerializer.Serialize(args),()=>true,workerLife.Token);
                return System.Text.Json.JsonSerializer.Deserialize<System.Text.Json.JsonElement>(reply);
            }
            var list=await Call("List",new{prefix="MC",profileRevision});
            var fileId=list.GetProperty("files")[0].GetProperty("fileId").GetString();
            var read=await Call("Read",new{prefix="MC",profileRevision,fileId});
            var document=read.GetProperty("document");
            var revision=document.GetProperty("revision").GetString();
            var text=document.GetProperty("text").GetString();
            var parsed=await Call("Parse",new{prefix="MC",profileRevision,fileId,revision,text,changes=Array.Empty<object>()});
            var id=parsed.GetProperty("document").GetProperty("fields").EnumerateArray().Single(f=>f.GetProperty("key").GetString()=="max-players").GetProperty("id").GetString();
            Task<System.Text.Json.JsonElement> Save(string value)=>Call("Save",new{prefix="MC",profileRevision,fileId,revision,text,changes=new[]{new{id,value}}});
            var attempts=await Task.WhenAll(Save("12"),Save("13"));
            if(!attempts[0].GetProperty("ok").GetBoolean()||attempts[1].GetProperty("ok").GetBoolean()||
                File.ReadAllText(file)!="max-players=12\r\nrcon.password=fixture-only\r\n")throw new Exception("Config conflict or preservation failure");
            await worker.Attach(core,new Uri(core.Source));
            int seq=81000;
            async Task<System.Text.Json.JsonElement> Recovery(string action,object payload){
                var message=System.Text.Json.JsonSerializer.Serialize(new{type=action=="export"?"profiles.export":"config."+action,requestId=++seq,profile=payload});
                await core.ExecuteScriptAsync("""
                    window.recoveryResult=null
                    window.recoveryCall=message=>{
                      const bridge=window.chrome.webview
                      function receive(ev){
                        if(ev.data?.requestId!==message.requestId)return
                        bridge.removeEventListener('message',receive)
                        window.recoveryResult=ev.data
                      }
                      bridge.addEventListener('message',receive)
                      bridge.postMessage(message)
                    }
                    """+"\nwindow.recoveryCall("+message+")");
                await WaitForPage("!!window.recoveryResult",token);
                return System.Text.Json.JsonSerializer.Deserialize<System.Text.Json.JsonElement>(await core.ExecuteScriptAsync("window.recoveryResult"));
            }
            var currentRevision=attempts[0].GetProperty("document").GetProperty("revision").GetString();
            var history=await Recovery("history",new{prefix="MC",profileRevision,fileId,revision=currentRevision});
            var historyId=history.GetProperty("document").GetProperty("items")[0].GetProperty("id").GetString();
            var preview=await Recovery("preview",new{prefix="MC",profileRevision,fileId,revision=currentRevision,historyId});
            if(preview.GetProperty("document").GetProperty("target").GetString()!=revision||preview.GetRawText().Contains("fixture-only")||
                history.GetRawText().Contains("fixture-only"))throw new Exception("Recovery preview failed");
            var restore=new{prefix="MC",profileRevision,fileId,revision=currentRevision,historyId,target=revision,confirm=true};
            if(!control.BeginProfileChange("MC"))throw new Exception("Could not reserve test profile");
            if((await Recovery("revert",restore)).GetProperty("ok").GetBoolean()||File.ReadAllText(file)==text)throw new Exception("Busy restore");
            control.EndProfileChange("MC");
            if(!(await Recovery("revert",restore)).GetProperty("ok").GetBoolean()||File.ReadAllText(file)!=text||
                control.Working)throw new Exception("Native restore failed");
            File.WriteAllText(Path.Combine(root,"accounts.pass"),"PASS native WebView2 bootstrap, observer, list, animation callbacks, export validation, config worker save and stale edit rejection");
            File.AppendAllText(Path.Combine(root,"accounts.pass"),Environment.NewLine+"PASS native recovery history, redacted preview, busy refusal, restore and reservation release");
            if(Environment.GetEnvironmentVariable("ECC_PICKER_TEST")=="1"){
                await core.ExecuteScriptAsync("""
                    window.libraryTimes=[]
                    requestAnimationFrame(function step(t){
                        const n=libraryTimes.push(t)
                        if(n===5||n===90)profilesNav.click()
                        if(n===45)profilesPage.querySelectorAll('.pl-row')[3].click()
                        if(n===65)home.click()
                        if(n<150)requestAnimationFrame(step)
                    })
                    """);
                await WaitForPage("libraryTimes.length===150",token);
                if(await core.ExecuteScriptAsync("!profilesPage.hidden&&profilesPage.querySelectorAll('.pl-row').length===8&&document.querySelector('#feed').clientHeight>0")!="true")throw new Exception("Native preview library or logs missing");
                var libraryTimes=await core.ExecuteScriptAsync("(()=>{const a=libraryTimes.slice(1).map((t,i)=>t-libraryTimes[i]).sort((a,b)=>a-b);return {intervals:a.length,p95:a[Math.floor(.95*a.length)],max:a.at(-1),overBudget:a.filter(t=>t>16.67).length}})()");
                File.AppendAllText(Path.Combine(root,"accounts.pass"),Environment.NewLine+"PASS native preview library, navigation and logs "+libraryTimes);
                await core.ExecuteScriptAsync("home.click()");
                const string filename="MC.ecc-profile.json";
                var exported=Path.Combine(root,filename);
                var template=Export(new{port=25565,capacity=14,priority="Normal",protocol="RCON",remote=25575,ram=4,
                    waiting=true,auto=false,drain=true,restart=360,warning=5,save=5,retries=3,backup=true,monitor=true,
                    poll=5,cpu=90,memory=90,useIntervals=false,restartDelay=10,idleFirst=0,idleEmpty=0});
                async Task<System.Text.Json.JsonElement> Pick(bool accept,string contents){
                    using var responder=new System.Windows.Forms.Timer{Interval=250};
                    bool sent=false;
                    var since=System.Diagnostics.Stopwatch.StartNew();
                    responder.Tick+=(_,_)=>{
                        if(!sent||since.Elapsed.TotalSeconds>5)
                            sent=PickerProbe.Respond(accept&&since.Elapsed.TotalSeconds<5);
                    };
                    responder.Start();
                    var result=await Recovery("export",new{filename,template=contents});
                    if(!sent)throw new Exception("No native picker");
                    return result;
                }
                if(!(await Pick(false,template)).GetProperty("cancelled").GetBoolean()||File.Exists(exported))throw new Exception("Cancel");
                if(!(await Pick(true,template)).GetProperty("ok").GetBoolean()||File.ReadAllText(exported)!=template)throw new Exception("Save");
                if((await Pick(true,template.Replace("25565","25566"))).GetProperty("ok").GetBoolean()||
                    File.ReadAllText(exported)!=template||Directory.EnumerateFiles(root,".ecc-export-*.tmp").Any())throw new Exception("Collision");
                File.AppendAllText(Path.Combine(root,"accounts.pass"),Environment.NewLine+"PASS native Save dialog cancel, exact template, no overwrite and no partial file");
            }
            if(Environment.GetEnvironmentVariable("ECC_CONCURRENT_TEST")=="1"){
                var password=Guid.NewGuid().ToString("N");
                browserAccounts!.Manage(System.Text.Json.JsonSerializer.SerializeToElement(new{op="Reset",username="fixtureowner",password}));
                int port;
                using(var socket=new System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback,0)){
                    socket.Start();port=((System.Net.IPEndPoint)socket.LocalEndpoint).Port;
                }
                var rev=Guid.NewGuid().ToString("N");
                bool charts=Environment.GetEnvironmentVariable("ECC_CHART_TEST")=="1";
                var servers=new[]{new{prefix="MC",gameId="mc",name="Minecraft",revision=rev,configRevision=profileRevision}};
                string Snapshot(int tick){
                    var time=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
                    var host=new{cpu=tick%100,cpuName="Fixture CPU",ram=8,ramTotal=16,gpu=42,vram=3,vramTotal=8,networkIn=10,networkOut=3};
                    var point=new{time,host,disk=new{drive="C:",read=1,write=2},players=1};
                    return System.Text.Json.JsonSerializer.Serialize(new{ok=true,servers,logs=Array.Empty<object>(),metrics=new{samples=new[]{point}}});
                }
                var snapshot=Snapshot(0);
                await using var app=new LanConsole(root,browserAccounts,new LanEndpoint("127.0.0.1",port,[],false),
                    (op,p,r,g,c)=>op=="status"?Task.FromResult(Volatile.Read(ref snapshot)):throw new InvalidOperationException()){ConfigWorker=worker.BrowserConfig};
                await app.StartAsync(token);
                if(charts){
                    DesktopPreferences.Recording=true;
                    DesktopTrace.DebugEnabled=true;
                    await core.ExecuteScriptAsync("""
                        perfPage.id='fleetPerformance';dashboard.before(perfPage)
                        showPerformance()
                        window.chartTick=0
                        window.loadTick=setInterval(()=>{
                          const i=++window.chartTick
                          if(i%5===0)eccPerformance.sample({time:Date.now(),host:{cpu:i%100,ram:8,ramTotal:16,gpu:42,vram:3,vramTotal:8,networkIn:10,networkOut:3},disk:{drive:'C:',read:1,write:2},servers:[]})
                          for(let k=0;k<10;k++)appendEntry('Test observation '+(i*10+k),'INFO','Program','12:00:00')
                          filterLogs()
                        },100)
                        """);
                    await WaitForPage("chartTick>5&&document.querySelectorAll('#fleetPerformance .pf-card').length===6",token);
                }
                await core.ExecuteScriptAsync("window.nativeFrames=[];requestAnimationFrame(function step(t){nativeFrames.push(t);if(nativeFrames.length<5000)requestAnimationFrame(step)})");
                var launch=new System.Diagnostics.ProcessStartInfo("node"){UseShellExecute=false,RedirectStandardInput=true,CreateNoWindow=true};
                launch.ArgumentList.Add(Path.Combine(source,"Desktop","Test-LanBrowser.cjs"));
                launch.ArgumentList.Add("--native");
                using var child=System.Diagnostics.Process.Start(launch)!;
                await child.StandardInput.WriteLineAsync(System.Text.Json.JsonSerializer.Serialize(new{url=app.Url,password,charts}));
                child.StandardInput.Close();
                if(charts){
                    var chartRecorder=new DesktopRecording(root);
                    int tick=0;
                    while(!child.HasExited&&!token.IsCancellationRequested){
                        Volatile.Write(ref snapshot,Snapshot(++tick));
                        DesktopTrace.Log("DEBUG","Fixture","Sampling concurrent charts.");
                        DesktopTrace.Log("CONTEXT","Fixture","Refreshing test server readings.");
                        DesktopTrace.Log("PERF","Fixture","Host observation",1);
                        chartRecorder.Sample(new{cpu=tick%100});
                        await Task.Delay(500,token);
                    }
                    await core.ExecuteScriptAsync("clearInterval(loadTick)");
                    DesktopPreferences.Recording=false;
                    await chartRecorder.Finish().WaitAsync(TimeSpan.FromSeconds(8),token);
                    var counters=System.Text.Json.JsonSerializer.SerializeToElement(chartRecorder.Status());
                    var saved=counters.GetProperty("written").GetInt64();
                    var lost=counters.GetProperty("dropped").GetInt64();
                    if(saved<2||lost!=0)throw new Exception("Concurrent recording health");
                    var lines=await core.ExecuteScriptAsync("chartTick*10");
                    File.AppendAllText(Path.Combine(root,"accounts.pass"),Environment.NewLine+"Recorder writes "+saved+", queue drops "+lost+", injected log rows "+lines);
                }
                await child.WaitForExitAsync(token);
                var timing=await core.ExecuteScriptAsync("(()=>{const a=nativeFrames.slice(1).map((t,i)=>t-nativeFrames[i]).sort((a,b)=>a-b);return {frames:a.length,p95:a[Math.floor(.95*a.length)],max:a.at(-1),overBudget:a.filter(t=>t>16.67).length,over20:a.filter(t=>t>20).length}})()");
                if(child.ExitCode!=0||File.ReadAllText(file)!="max-players=12\r\nrcon.password=fixture-only\r\n")throw new Exception("Concurrent browser fixture failed");
                File.AppendAllText(Path.Combine(root,"accounts.pass"),Environment.NewLine+"PASS concurrent browser writes and preserved credential. Native frame sample "+timing);
            }
            workerLife.Cancel();
            return;
        }
        var measurements=new List<object>();
        async Task Probe(string page){
            if(Environment.GetEnvironmentVariable("ECC_MATRIX")!="1")return;
            foreach(bool rec in new[]{false,true})
            foreach(bool mirror in new[]{false,true}){
                string stage=page+(rec?"-rec":"-idle")+(mirror?"-capture":"-local");
                DesktopPreferences.Recording=rec;
                DesktopTrace.DebugEnabled=true;
                var recorder=new DesktopRecording(root);
                using var self=System.Diagnostics.Process.GetCurrentProcess();
                var before=self.TotalProcessorTime;
                int captures=0,samples=0;
                await core.ExecuteScriptAsync("window.stage='"+stage+"'");
                var clock=System.Diagnostics.Stopwatch.StartNew();
                while(clock.ElapsedMilliseconds<4500){
                    if(clock.ElapsedMilliseconds>=samples*500){
                        DesktopTrace.Log("DEBUG","Fixture","Collecting test sample.");
                        DesktopTrace.Log("CONTEXT","Fixture","Reading synthetic observations.");
                        DesktopTrace.Log("PERF","Fixture","Test observation",1);
                        recorder.Sample(new {cpu=samples++});
                    }
                    if(mirror){
                        var frame=await MirrorAsync(core,()=>true,null,token);
                        if(frame==null||frame.Length==0)throw new Exception("No WebView capture");
                        captures++;
                    }
                    await Task.Delay(34,token);
                }
                self.Refresh();
                var cpu=(self.TotalProcessorTime-before).TotalMilliseconds;
                var duration=clock.Elapsed.TotalMilliseconds;
                DesktopPreferences.Recording=false;
                await recorder.Finish().WaitAsync(TimeSpan.FromSeconds(8),token);
                var status=System.Text.Json.JsonSerializer.SerializeToElement(recorder.Status());
                long written=status.GetProperty("written").GetInt64();
                if(rec&&(written<2||status.GetProperty("dropped").GetInt64()!=0))throw new Exception("Recording did not keep up");
                measurements.Add(new{stage,captures,samples,duration,cpu,self.WorkingSet64,written=rec?written:0});
            }
        }
        async Task Stage(string name,string action,int duration,string ready){
            if(await core.ExecuteScriptAsync("(()=>{window.stage='"+name+"';"+action+";return true})()")!="true")throw new Exception(name+" failed");
            await WaitForPage(ready,token);
            await Task.Delay(duration,token);
        }
        try{
            await core.ExecuteScriptAsync("""
                window.stage='warmup'
                window.samples4=[]
                window.actions4=[]
                window.act4=fn=>{const t=performance.now(),label=stage;fn();requestAnimationFrame(()=>actions4.push([label,performance.now()-t]))}
                ;(function frame(prev){
                    requestAnimationFrame(()=>{const n=performance.now();samples4.push([stage,n-prev]);frame(n)})
                })(performance.now())
                """);
            await Task.Delay(1200,token);
            await Stage("idle","home.click()",3000,"!dashboard.hidden");
            await Probe("dashboard");
            await Stage("graphs","""
                perfPage.id='fleetPerformance';dashboard.before(perfPage)
                const sample=(time,i)=>eccPerformance.sample({time,host:{cpu:i%100,ram:i%32,ramTotal:32,gpu:i%85,vram:i%12,vramTotal:12,networkIn:i%55,networkOut:i%30},disk:{drive:'C',read:i%80,write:i%22},servers:[]})
                const end=Date.now()
                for(let i=0;i<1200;i++)sample(end-(1199-i)*500,i)
                let j=1200
                window.tick4=setInterval(()=>sample(Date.now(),j++),500)
                act4(()=>showPerformance())
                """,10000,"document.querySelectorAll('#fleetPerformance canvas').length===6 && perfPage.clientWidth>0");
            await Probe("performance");
            await Stage("join","clearInterval(tick4);act4(()=>profiles.find(p=>p.id==='spt').nav.click())",2000,"sim.id==='spt' && !desk.hidden && control.querySelector('.joinInfo').textContent.includes('Preview example')");
            await Stage("return","act4(()=>home.click())",1500,"!dashboard.hidden");
            if(await core.ExecuteScriptAsync("!eccErrors.length && actions4.length===3 && samples4.length>100")!="true")throw new Exception("Check fixture results");
        }finally{
            var data=await core.ExecuteScriptAsync("({frames:samples4,actions:actions4,errors:eccErrors,stage,visibility:document.visibilityState})");
            File.WriteAllText(Path.Combine(root,"frames.json"),data);
            File.WriteAllText(Path.Combine(root,"probe.json"),System.Text.Json.JsonSerializer.Serialize(measurements));
        }
    }
}
"@
$env:DOTNET_CLI_HOME="$run/cli"
$env:DOTNET_GENERATE_ASPNET_CERTIFICATE='false'
$env:DOTNET_ADD_GLOBAL_TOOLS_TO_PATH='false'
$env:DOTNET_CLI_TELEMETRY_OPTOUT='1'
$env:ECC_SOURCE=$root
$env:ECC_ACCOUNT_TEST=if($Accounts){'1'}else{'0'}
$env:ECC_PICKER_TEST=if($ProfilePicker){'1'}else{'0'}
$env:ECC_CONCURRENT_TEST=if($Concurrent){'1'}else{'0'}
$env:ECC_CHART_TEST=if($ChartLoad){'1'}else{'0'}
$env:ECC_WEB_SOURCE=$root
if($Baseline){
    $gitRoot=if(Test-Path "$root/ECC-Git/.git"){"$root/ECC-Git"}else{$root}
    git -C $gitRoot archive -o "$run/web.zip" df9ad75 eccV1.5/Desktop/Web
    if($LASTEXITCODE){throw "Baseline source unavailable"}
    Expand-Archive -LiteralPath "$run/web.zip" -DestinationPath "$run/baseline"
    $env:ECC_WEB_SOURCE="$run/baseline/eccV1.5"
}
$env:WEBVIEW2_USER_DATA_FOLDER=$null
$env:WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS='--disable-background-networking --host-resolver-rules="MAP * ~NOTFOUND, EXCLUDE 127.0.0.1"'
$env:ECC_WEBVIEW_GPU=if($Gpu){'1'}else{'0'}
$env:ECC_MATRIX=if($Matrix){'1'}else{'0'}
Write-Output $run.FullName
& dotnet build "$work/Ecc.Desktop.csproj" -c Release --nologo -v:q -o "$work/bin/Probe" |Set-Content "$run/build.log"
if($LASTEXITCODE){Get-Content "$run/build.log"|Select-String 'error '|Select-Object -First 3;throw 'Build failed'}
$manifest=Get-Content Requirements/Windows-x64.json -Raw|ConvertFrom-Json
$dotnet='Requirements/'+($manifest.Groups|Where-Object Folder -like 'DotNet/*').Folder+'/dotnet.exe'
& $dotnet "$work/bin/Probe/Ecc.Desktop.dll" --smoke "$run/unused.png"
if($LASTEXITCODE){throw 'Native fixture failed'}
if($Accounts){Get-Content "$run/accounts.pass";return}
$result=Get-Content "$run/frames.json" -Raw|ConvertFrom-Json
foreach($name in @('idle','graphs','join','return')+@((Get-Content "$run/probe.json" -Raw|ConvertFrom-Json) | ForEach-Object {if($_){$_.stage}})){
    $frames=@($result.frames|Where-Object {$_[0] -eq $name}|ForEach-Object {$_[1]}|Sort-Object)
    [pscustomobject]@{Stage=$name;Count=$frames.Count;FPS=1000/($frames|Measure-Object -Average).Average;P95=$frames[[Math]::Ceiling(.95*$frames.Count)-1];Max=$frames[-1]}
}
