'use strict'
// node Tools/Test-Phase4Matrix.cjs [smoke|working|df9ad75]. Node 24, Edge, pwsh 7.6+.
const fs=require('node:fs'),path=require('node:path'),{spawn,execFileSync}=require('node:child_process')
const {pathToFileURL}=require('node:url'),{createInterface}=require('node:readline')
const root=path.resolve(__dirname,'..'),web=path.join(root,'Desktop/Web')
// Use an independent browser and recording host for each build.
// LAN is a JPEG capture/decode proxy over loopback CDP, not authenticated LAN.
// CPU percent uses one logical core. Display includes paintPlots.
// The preview needs the same Performance container that native mode mounts.
const revision=process.argv[2]
if(!revision){
 for(const build of ['df9ad75','working'])execFileSync(process.execPath,[__filename,build],{stdio:'inherit',timeout:120000})
 process.exit(0)
}
if(!['smoke','working','df9ad75'].includes(revision))throw Error('Expected smoke, working or df9ad75')
const gitRoot=fs.existsSync(path.join(root,'ECC-Git','.git'))?path.join(root,'ECC-Git'):root
fs.mkdirSync(path.join(root,'Desktop/Host/obj'),{recursive:true})
const tmp=fs.mkdtempSync(path.join(root,'Desktop/Host/obj/phase4-'))
console.log(tmp)
const wait=ms=>new Promise(r=>setTimeout(r,ms))
const browserPath=[process.env['ProgramFiles(x86)'],process.env.ProgramFiles,process.env.LOCALAPPDATA].filter(Boolean)
 .map(dir=>path.join(dir,'Microsoft','Edge','Application','msedge.exe')).find(file=>fs.existsSync(file))
if(!browserPath)throw Error('The Edge browser is required for this developer test')
const edge=spawn(browserPath,
 ['--headless=new','--no-first-run','--disable-background-networking','--disable-sync','--disable-component-update','--host-resolver-rules=MAP * ~NOTFOUND','--remote-debugging-port=0','--user-data-dir='+path.join(tmp,'edge'),'about:blank'],{windowsHide:true,stdio:'ignore'})
const host=spawn('pwsh',['-NoProfile','-File',path.join(__dirname,'Test-Phase4Matrix.ps1'),path.join(tmp,'storage')],{windowsHide:true,stdio:['pipe','pipe','inherit']})
const lines=createInterface({input:host.stdout})[Symbol.asyncIterator]()
async function send(line){
 if(line)host.stdin.write(line+'\n')
 const result=await lines.next()
 if(result.done)throw Error('Recorder exited')
 return result.value
}
async function connect(url){
 const ws=new WebSocket(url)
 await new Promise((r,f)=>{ws.onopen=r;ws.onerror=f})
 let id=0,pending=new Map()
 ws.onclose=()=>{for(const finish of pending.values())finish({error:{message:'CDP closed'}})}
 ws.onmessage=e=>{
   const m=JSON.parse(e.data)
   if(m.method==='Runtime.exceptionThrown')throw Error(JSON.stringify(m.params.exceptionDetails))
   if(m.id){pending.get(m.id)(m);pending.delete(m.id)}
 }
 return (method,params={})=>new Promise(r=>{pending.set(++id,r);ws.send(JSON.stringify({id,method,params}))}).then(m=>{if(m.error)throw Error(m.error.message);return m.result})
}
function setup(view){
 let seed=12
 Math.random=()=>((seed=seed*16807%2147483647)/2147483647)
 window.draws=[]
 for(const name of ['display','paintPlots']){
   const fn=window[name]
   window[name]=function(...a){
     const start=performance.now(),value=fn.apply(this,a)
     draws.push({name,ms:performance.now()-start})
     return value
   }
 }
 const orig=window.eccDiagnostic
 window.eccDiagnostic=(level,area,msg,ms,...rest)=>{
   if(level==='ERROR')throw Error(msg)
   if(msg.startsWith('Rendered performance'))draws.push({name:'charts',ms})
   return orig?.(level,area,msg,ms,...rest)
 }
 if(view==='Performance'){perfPage.id='fleetPerformance';dashboard.before(perfPage);showPerformance()}
 else showDashboard()
 const epoch=Date.now()
 window.pushSample=i=>{
   const point={time:epoch+500*i,host:{cpu:i%2?75:25,ram:3,ramTotal:8,gpu:30,vram:2,networkIn:1,networkOut:1},
     disk:{drive:'D',read:10,write:5},servers:[{name:'Demo',prefix:'MC',online:true,started:1,cpu:15,ram:2,players:1,read:2,write:1}],ai:{requestMs:900,promptTokens:400,outputTokens:140}}
   eccPerformance.sample(point)
   return point.host
 }
 for(let i=-1200;i<0;i++)pushSample(i)
 window.frames=[]
 let prev
 function frame(t){if(prev)frames.push(t-prev);prev=t;requestAnimationFrame(frame)}
 requestAnimationFrame(frame)
 return [dashboard.hidden,perfPage.hidden,profiles.length]
}
async function run(){
 const info=path.join(tmp,'edge','DevToolsActivePort')
 for(let i=0;i<100&&!fs.existsSync(info);i++)await wait(100)
 const [port,endpoint]=fs.readFileSync(info,'utf8').trim().split(/\r?\n/)
 const address='127.0.0.1:'+port
 const browser=await connect('ws://'+address+endpoint)
 const page=(await (await fetch('http://'+address+'/json/list')).json()).find(t=>t.type==='page')
 const call=await connect(page.webSocketDebuggerUrl)
 const js=async expression=>{
   const m=await call('Runtime.evaluate',{expression,returnByValue:true,awaitPromise:true})
   if(m.exceptionDetails)throw Error(m.exceptionDetails.exception.description)
   return m.result.value
 }
 try{
  await send()
  await send('start true');await send('sample {}');await send('end')
  await call('Runtime.enable')
  await call('Emulation.setDeviceMetricsOverride',{width:1600,height:900,mobile:false,deviceScaleFactor:1})
  await call('Page.addScriptToEvaluateOnNewDocument',{source:'let fixtureSeed=1;Math.random=()=>((fixtureSeed=fixtureSeed*16807%2147483647)/2147483647)'})
  async function snapshot(){
    const {processInfo}=await browser('SystemInfo.getProcessInfo')
    const rows=JSON.parse(await send('memory '+[host.pid,...processInfo.map(p=>p.id)].join(' ')))
    return rows.filter(Boolean).map(row=>({...row,type:row.Id===host.pid?'recorder':processInfo.find(p=>p.id===row.Id).type}))
  }
  await snapshot() // Warm up process enumeration before the first measurement.
  const smoke=process.argv.includes('smoke'),results=[]
  {
   const rev=smoke?'working':revision
   const target=path.join(tmp,rev)
   fs.mkdirSync(target)
   for(const file of fs.readdirSync(web).filter(x=>/\.(html|css|js)$/.test(x))){
     const bytes=rev==='working'?fs.readFileSync(path.join(web,file)):execFileSync('git',['-C',gitRoot,'show',rev+':eccV1.5/Desktop/Web/'+file])
     fs.writeFileSync(path.join(target,file),bytes)
   }
   for(const view of ['Dashboard','Performance'])for(const rec of smoke?[true]:[false,true])for(const lan of smoke?[true]:[false,true]){
    await call('Page.navigate',{url:pathToFileURL(path.join(target,'index.html')).href+'?case='+results.length})
    await wait(600)
    const visible=await js('('+setup.toString()+')('+JSON.stringify(view)+')')
    if(visible[0]!== (view==='Performance')||visible[1]===visible[0])throw Error('visibility '+visible)
    await wait(600)
    await send('start '+rec)

    const before=await snapshot()
    await js('frames.length=draws.length=0')
    const start=performance.now()
    let running=lan,count=0,bytes=0
    const mirror=(async()=>{
     while(running){
      const t=performance.now()
      const {data}=await call('Page.captureScreenshot',{format:'jpeg',quality:80})
      await js('createImageBitmap(new Blob([Uint8Array.fromBase64('+JSON.stringify(data)+')],{type:"image/jpeg"})).then(bitmap=>bitmap.close())')
      bytes+=Buffer.byteLength(data,'base64');count++
      await wait(Math.max(8,34-performance.now()+t))
     }
    })()
    const ticks=smoke?2:8
    for(let i=0;i<ticks;i++){
     await send('sample '+JSON.stringify(await js('pushSample('+i+')')))
     await wait(Math.max(0,start+(i+1)*500-performance.now()))
    }
    running=false
    await mirror
    const status=JSON.parse(await send('end'))
    const after=await snapshot(),elapsed=performance.now()-start
    const {frames,draws}=await js('({frames,draws})')
    if(!draws.some(d=>d.name===(view==='Performance'?'charts':'display'))||!frames.length||status.dropped||(rec?status.written<Math.ceil(ticks/4):status.written>0)||lan&&!count)throw Error(JSON.stringify({status,count,frames:frames.length}))
    const processes=after.map(row=>({...row,cpuPctOneCore:100*(row.ms-before.find(p=>p.Id===row.Id)?.ms)/elapsed}))
    const sorted=frames.slice().sort((a,b)=>a-b)
    const summary={rev,view,rec,lan,elapsed,count,bytes,written:status.written,recordedBytes:status.bytesWritten,p95:sorted[Math.ceil(sorted.length*.95)-1],max:sorted.at(-1),draws:draws.length}
    const drawTimes=draws.filter(d=>d.name===(view==='Performance'?'charts':'display')).map(d=>d.ms)
    const edgeRows=processes.filter(p=>p.type!=='recorder')
    Object.assign(summary,{
      meanDrawMs:drawTimes.reduce((sum,t)=>sum+t,0)/drawTimes.length,
      drawCount:drawTimes.length,
      edgeCPU:edgeRows.reduce((sum,p)=>sum+p.cpuPctOneCore,0),
      recorderCPU:processes.find(p=>p.type==='recorder').cpuPctOneCore,
      edgePrivateMiB:edgeRows.reduce((sum,p)=>sum+p.PrivateMemorySize64,0)/1048576,
      recorderPrivateMiB:processes.find(p=>p.type==='recorder').PrivateMemorySize64/1048576
    })
    console.log(JSON.stringify(summary))
    results.push({summary,visible,frames,draws,processes,before})
    fs.writeFileSync(path.join(tmp,'matrix.json'),JSON.stringify(results,null,2))
   }
  }
 }finally{await browser('Browser.close')}
}
run().catch(e=>{console.error(e);process.exitCode=1}).finally(()=>{host.stdin.end();edge.kill()})
