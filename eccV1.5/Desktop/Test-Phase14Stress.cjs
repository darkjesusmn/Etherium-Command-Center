'use strict'
// From project root, Edge installed, Playwright on NODE_PATH. Independent offline
// producers compete for resources. This does not exercise LAN transport or WebView2.
const {chromium}=require('playwright'),fixture=require('./Test-Phase8Library.cjs')
const fs=require('node:fs'),path=require('node:path'),os=require('node:os')
const {pathToFileURL}=require('node:url'),assert=require('node:assert/strict')
const exec=require('node:util').promisify(require('node:child_process').execFile)
const options={cwd:path.dirname(__dirname),windowsHide:true,timeout:45000}
const read=name=>fs.readFileSync(path.join(__dirname,name),'utf8')
const views=read('Test-Phase10Views.cjs'),history=read('Test-RecordingHistory.ps1')
function between(text,start,end){
  const a=text.indexOf(start),b=text.indexOf(end,a+start.length)
  assert.ok(a>=0&&b>a,'Fixture anchor changed '+start)
  return text.slice(a+start.length,b)
}
// Reuse the exact Phase 10 setup and stress callback in both pages, extending metrics.
const setup=between(views,'await page.evaluate(','\n    const host=page.locator').trim().slice(0,-1)
const measure=between(views,'sample=await list.evaluate(',',combined)}finally')
  .replace('return {intervals:',`const segments={}
    for(let i=1;i<frames.length;i++){
      // Iteration i writes after frames[i-1], before frames[i].
      const key=(i%120<36?'resize':'steady')+(i%6===0?'+logs':'')
      const row=segments[key]??={n:0,misses:0,max:0}
      const elapsed=frames[i]-frames[i-1]
      row.n++
      if(elapsed>1000/60)row.misses++
      row.max=Math.max(row.max,elapsed)
    }
    return {segments,startMs:performance.timeOrigin+opened,endMs:performance.timeOrigin+frames.at(-1),duration,
    p50:delta[Math.ceil(delta.length*.5)-1],p99:delta[Math.ceil(delta.length*.99)-1],
    reportedDroppedRows:calls.reduce((n,c)=>n+(c.area==='LiveLogs'?Number(c.description?.match(/Queued rows dropped ([0-9]+)/)?.[1]||0):0),0),
    intervals:`)
function fingerprint(){
  const hash=require('node:crypto').createHash('sha256')
  for(const name of [...fs.readdirSync(path.join(__dirname,'Web'),{recursive:true}).map(n=>'Web/'+n),
    ...['DesktopRecording','DesktopTrace','DesktopPreferences','DiagnosticExports'].map(n=>'Host/'+n+'.cs'),
    'DiscordRules.ps1','WorkerTiming.ps1','Test-Phase11Rules.ps1','Test-Phase8Library.cjs',
    'Test-RecordingHistory.ps1','Test-Phase10Views.cjs','Test-Phase14Stress.cjs','Ecc.Version.props'].sort()){
    const file=path.join(__dirname,name)
    if(fs.statSync(file).isFile())hash.update(name).update('\0').update(fs.readFileSync(file))
  }
  return hash.digest('hex')
}
async function recorder(root){
  // Use the real recorder and normal sampling throttle from the history fixture.
  assert.ok(history.includes('        long free='))
  const script=history.slice(0,history.indexOf('        long free='))+`
        var rec=new DesktopRecording(root);
        var clock=Stopwatch.StartNew();
        int submitted=0;
        while(clock.ElapsedMilliseconds<14500){
            DesktopTrace.Log("CONTEXT","Phase14","Synthetic event "+submitted);
            rec.Sample(new {cpu=++submitted,ram=7});
            if(submitted==1) File.WriteAllText(Path.Combine(root,"ready"),"ready");
            Thread.Sleep(500);
        }
        DesktopPreferences.Recording=false;
        rec.Finish().GetAwaiter().GetResult();
        var status=Status(rec);
        int rows=0;
        foreach(var file in Directory.GetFiles(root,"Performance-*.jsonl",SearchOption.AllDirectories))
            foreach(var line in File.ReadLines(file)){
                using var doc=JsonDocument.Parse(line);
                doc.RootElement.GetProperty("cpu").GetInt32();
                rows++;
            }
        return JsonSerializer.Serialize(new {submitted,rows,status,elapsedMs=clock.ElapsedMilliseconds});
    }
}
`+history.slice(history.indexOf("'@ + [Environment]"),history.indexOf('$root=Join-Path'))+
  '[Ecc.Desktop.RecordingHistory]::Run($env:ECC_STRESS_ROOT)'
  const {stdout}=await exec('pwsh',['-NoProfile','-NonInteractive','-EncodedCommand',Buffer.from(script,'utf16le').toString('base64')],
    {...options,env:{...process.env,ECC_STRESS_ROOT:root}})
  return JSON.parse(stdout)
}
async function prepare(browser,errors){
  const page=await browser.newPage({offline:true,viewport:{width:1920,height:1080},reducedMotion:'reduce'})
  page.on('pageerror',e=>errors.push(e.message))
  page.setDefaultTimeout(8000)
  await page.route('**/*',r=>r.request().url().startsWith('file:')?r.continue():r.abort())
  await page.addInitScript(fixture)
  await page.goto(pathToFileURL(path.join(__dirname,'Web/index.html')).href)
  await page.waitForFunction(()=>window.eccProfilesLoaded===true)
  await page.evaluate('('+setup+')()')
  await page.evaluate(()=>show('mc'))
  const list=page.locator('#phase10 .mv-list')
  await list.waitFor()
  return list
}
async function run(){
  const root=fs.mkdtempSync(path.join(__dirname,'Host/obj/stress14-'))
  console.log(root)
  const build=fingerprint(),errors=[],worker=[]
  const browser=await chromium.launch({channel:'msedge',headless:true,args:['--disable-background-networking']})
  let running=true
  try{
    const lists=await Promise.all([prepare(browser,errors),prepare(browser,errors)])
    if(process.argv.includes('--baseline')){
      // Same open catalogs without navigation, injected logs, matcher or REC.
      const clients=await Promise.all(lists.map(list=>list.page().evaluate(async()=>{
        const frames=[]
        const start=performance.now()
        while(performance.now()-start<12000)frames.push(await new Promise(requestAnimationFrame))
        const delta=frames.slice(1).map((t,i)=>t-frames[i]).sort((a,b)=>a-b)
        return {duration:frames.at(-1)-frames[0],intervals:delta.length,
          p50:delta[Math.floor(delta.length*.5)],p95:delta[Math.floor(delta.length*.95)],
          p99:delta[Math.floor(delta.length*.99)],max:delta.at(-1),over16_67:delta.filter(t=>t>1000/60).length}
      })))
      assert.deepEqual(errors,[])
      assert.equal(build,fingerprint())
      fs.writeFileSync(path.join(root,'baseline.json'),JSON.stringify({build,edge:browser.version(),clients},null,2))
      console.log(JSON.stringify(clients))
      return
    }
    const recording=recorder(root).catch(e=>e)
    while(!fs.existsSync(path.join(root,'ready'))){
      const result=await Promise.race([recording,new Promise(resolve=>setTimeout(resolve,50))])
      if(result)throw result
    }
    const matcher=(async()=>{
      while(running){
        const startMs=Date.now()
        const {stdout}=await exec('powershell.exe',['-NoProfile','-NonInteractive','-File',path.join(__dirname,'Test-Phase11Rules.ps1'),'-Worker'],options)
        assert.match(stdout,/PASS - 3000 worker evaluations/)
        worker.push({startMs,endMs:Date.now(),result:stdout.trim()})
      }
    })().catch(e=>e)
    const trace=process.argv.includes('--trace')?await browser.newBrowserCDPSession():null
    const costs={},longest=[]
    if(trace){
      // Aggregate durations only. Do not persist browser events, URLs or script contents.
      trace.on('Tracing.dataCollected',({value})=>{
        for(const e of value){
          if(e.ph!=='X'||!['Layout','UpdateLayoutTree','Paint','PrePaint','RasterTask','FunctionCall','RunTask','MajorGC','MinorGC'].includes(e.name))continue
          const ms=e.dur/1000
          const c=costs[e.name]??={count:0,total:0,max:0,overBudget:0}
          c.count++;c.total+=ms;c.max=Math.max(ms,c.max)
          if(ms>1000/60)c.overBudget++
          if(ms>=50){
            longest.push({name:e.name,ms})
            longest.sort((a,b)=>b.ms-a.ms)
            longest.length=Math.min(16,longest.length)
          }
        }
      })
      await trace.send('Tracing.start',{categories:'devtools.timeline,disabled-by-default-devtools.timeline,toplevel',transferMode:'ReportEvents'})
    }
    const clients=await Promise.all(lists.map(list=>list.page().evaluate("("+measure+")(document.querySelector('#phase10 .mv-list'),true)"))).finally(()=>{running=false})
    if(trace){
      const complete=new Promise(resolve=>trace.once('Tracing.tracingComplete',resolve))
      await trace.send('Tracing.end')
      const {dataLossOccurred}=await complete
      fs.writeFileSync(path.join(root,'costs.json'),JSON.stringify({build,costs,longest,dataLossOccurred},null,2))
      await trace.detach()
    }
    const failure=await matcher,rec=await recording
    if(failure||rec instanceof Error)throw failure||rec
    const report={build,unchanged:build===fingerprint(),version:read('Ecc.Version.props').match(/<Version>([^<]+)/)[1],
      edge:browser.version(),os:os.release(),cpu:os.cpus()[0].model,logical:os.cpus().length,memoryBytes:os.totalmem(),
      viewport:'1920x1080 reduced motion',clients,worker,rec,errors}
    fs.writeFileSync(path.join(root,'summary.json'),JSON.stringify(report,null,2))
    console.log(JSON.stringify({build,clients,workerRuns:worker.length,rows:rec.rows,drops:rec.status.dropped,errors}))
    assert.ok(report.unchanged&&worker.length)
    assert.ok(Math.min(...clients.map(c=>c.endMs))-Math.max(...clients.map(c=>c.startMs))>11000)
    assert.deepEqual(errors,[])
    assert.ok(rec.rows>=6&&rec.rows===rec.status.written&&rec.status.dropped===0&&rec.status.queued===0)
    for(const c of clients){
      assert.ok(c.chat>100&&c.keys>0&&c.peakMounted>0&&c.rules===1000&&c.lastChat===String(c.chat))
      assert.equal(c.queued+c.drops+c.reportedDroppedRows,0)
    }
  }finally{running=false;await browser.close()}
}
run().catch(e=>{console.error(e.message?.slice(-1000)||e);process.exitCode=1})
