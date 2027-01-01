'use strict'
// Exercise the desktop pages in an offline browser. No games, credentials or network calls.
const {chromium}=require('playwright')
const assert=require('node:assert/strict'),path=require('node:path'),{pathToFileURL}=require('node:url')
const fixture=require('./Test-Phase8Library.cjs')
function bridge(){
  const h=chrome.webview,old=h.postMessage
  window.tasks=[]
  window.plan=null
  for(const p of profiles)p.setup.revision='A'.repeat(64)
  window.operationRequest=async()=>({schedules:[],history:[]})
  h.postMessage=m=>{
    if(m.type!=='server.planning')return old(m)
    const {op,range,prefix,targets}=m.profile
    tasks.push(m.profile)
    let result
    if(op==='History'){
      const [count,stepMs]={week:[168,3600000],day:[96,900000],month:[120,21600000],hour:[60,60000]}[range]
      const now=Date.now()
      result={prefix,range,stepMs,points:Array.from({length:count},(_,i)=>{
        const time=now-(count-i)*stepMs
        return i===17?null:{time,samples:10,cpu:i%60,ram:2,cpuTemp:43,gpuTemp:30,players:3,
          uptimeSec:123,crashes:0,diskGrowthGiB:.3,read:1,write:2,markers:i===18?['Sampling resumed']:[],
          gap:i===18,firstMs:time,lastMs:time+stepMs-1,pairedSamples:10,pairedLastMs:time+stepMs-1}
      })}
    }else if(op==='Capacity'){
      result=targets[0]?.prefix==='VH'?{confidence:'Moderate',headline:'Limited memory after launch',
        detail:'Projected 26.7 GiB',warning:true,cpu:36,ram:8.7,host:{cpu:28,ram:18,ramTotal:28},samples:1420,hours:4,lastMs:Date.now()}:
        {confidence:'Insufficient',headline:'Too few samples',hours:0}
    }else{
      if(op==='Schedule')plan={...m.profile,id:'fixture',status:'Scheduled',completed:0,total:10,targets:targets.map(t=>t.prefix)}
      if(op==='Cancel')plan.status='Cancelled'
      if(op==='Recover')plan.status='Recovered'
      result=plan&&{...plan}
    }
    queueMicrotask(()=>h.dispatchEvent(new MessageEvent('message',{data:{requestId:m.requestId,ok:true,result}})))
  }
  showPerformance()
}
async function run(){
  const browser=await chromium.launch({channel:'chrome',headless:true,args:['--disable-background-networking']})
  try{
    const page=await browser.newPage({viewport:{width:1920,height:1080},offline:true})
    page.setDefaultTimeout(5000)
    const errors=[]
    page.on('pageerror',e=>{errors.push(e.message);console.error(e.message)})
    await page.addInitScript(fixture)
    await page.goto(pathToFileURL(path.join(__dirname,'Web/index.html')).href)
    await page.waitForFunction(()=>window.eccProfilesLoaded&&profiles.some(p=>p.online))
    await page.evaluate(bridge)
    const click=(root,name)=>page.locator(root).getByRole('button',{name,exact:true}).click()
    const perf=name=>click('#fleetPerformance .pf-switch',name)
    await perf('History')
    await page.locator('svg.p12-chart').waitFor()
    await page.selectOption('[data-history=target]','MC')
    await page.click('[data-range=week]')
    await page.selectOption('[data-history=metric]','ram')
    assert.match(await page.innerText('[data-history=markers]'),/Sampling resumed/)
    await page.click('[data-history=table] summary')
    await page.locator('[data-history=table] tr').last().waitFor()
    assert.equal(await page.locator('[data-history=table] tr').count(),169)
    await page.click('[data-history=table] summary')
    const timing=await page.evaluate(async stress=>{
      const deltas=[]
      const start=await new Promise(requestAnimationFrame)
      let last=start,next=start,lines=0,samples=0,refreshes=0,missed=0
      const before=performance.memory?.usedJSHeapSize
      for(let i=0;i<120||last-start<(stress?15000:2000);i++){
        const now=await new Promise(requestAnimationFrame)
        deltas.push(now-last)
        last=now
        if(now>=next){
          next+=500
          samples++
          chrome.webview.dispatchEvent(new MessageEvent('message',{data:{type:'performance.sample',time:Date.now(),
            host:{cpu:20+samples,ram:5,ramTotal:16,disks:[]}}}))
          const read=document.querySelector('[data-history=refresh]')
          if(read.disabled)missed++
          else {read.click();refreshes++}
        }
        if(stress&&i%6===0){
          appendServerLogs(Array.from({length:12},()=>({text:'Load check '+(++lines)})))
        }
        if(stress&&i%120===0){
          const m=document.querySelector('[data-history=metric]')
          m.value=m.value==='ram'?'cpu':'ram'
          m.dispatchEvent(new Event('change'))
        }
      }
      const m=document.querySelector('[data-history=metric]')
      if(m.value!=='ram'){m.value='ram';m.dispatchEvent(new Event('change'))}
      for(let n=0;n<60&&queuedRows.length;n++)await new Promise(requestAnimationFrame)
      deltas.sort((a,b)=>a-b)
      return {durationMs:Math.round(last-start),intervals:deltas.length,over16:deltas.filter(d=>d>16.67).length,
        lines,samples,refreshes,missed,queued:queuedRows.length,heapDeltaMiB:before?+((performance.memory.usedJSHeapSize-before)/1048576).toFixed(2):null,
        fps:+(deltas.length*1000/(last-start)).toFixed(1),p95Ms:+deltas[Math.floor(deltas.length*.95)].toFixed(1),maxMs:+deltas.at(-1).toFixed(1)}
    },process.argv.includes('--stress'))
    assert.equal(timing.queued,0)
    assert.equal(timing.missed,0)
    assert.equal(await page.inputValue('[data-history=target]'),'MC')
    assert.equal(await page.inputValue('[data-history=metric]'),'ram')
    await perf('Resource planning')
    await page.selectOption('[aria-label="Launch profile"]','HY')
    await page.getByText('Too few samples').waitFor()
    await page.selectOption('[aria-label="Launch profile"]','VH')
    await page.getByText('Limited memory after launch').waitFor()
    assert.equal(await page.locator('.p12-bar').count(),2)
    await perf('Host')
    await page.evaluate(()=>confirmServers('Start',[profiles.find(p=>p.prefix==='VH')]))
    await page.locator('.p12-advice').getByText('Limited memory after launch',{exact:false}).waitFor()
    assert.equal(await page.isDisabled('#confirm'),false)
    await page.keyboard.press('Escape')
    await page.waitForSelector('.serverConfirm',{state:'detached'})
    await page.setViewportSize({width:1366,height:768})
    await page.evaluate(()=>showOperations())
    await click('.eo-tabs','Maintenance')
    const scope='.eo-maintenance'
    await page.selectOption(scope+' [name=prefix]','MC')
    assert.equal(await page.locator(scope+' [name=update]').count(),0)
    assert.equal(await page.isDisabled(scope+' [name=backup]'),true)
    await click(scope,'Review maintenance')
    await page.evaluate(()=>{window.fixturePid={MC:++profiles.find(p=>p.prefix==='MC').pid}})
    await click('.eo-editor','Schedule maintenance')
    await page.getByText(/no longer current/).waitFor()
    await click('.eo-editor','Back')
    await click(scope,'Review maintenance')
    await click('.eo-editor','Schedule maintenance')
    await click(scope,'Cancel maintenance')
    await click('.eo-editor','Confirm cancellation')
    await page.evaluate(()=>{plan.status='Review';plan.step='Verify';plan.current='MC';plan.message='Check server'})
    await click('.eo-tabs','Queue')
    await page.locator('[data-plan=status]').getByText(/Automatic actions paused/).waitFor()
    await click('[data-plan=status]','View maintenance')
    await click(scope,'Review recovery')
    await click('.eo-editor','Acknowledge review')
    await page.check('.eo-editor [name=reviewed]')
    await click('.eo-editor','Acknowledge review')
    const writes=await page.evaluate(()=>tasks.filter(t=>['Schedule','Cancel','Recover'].includes(t.op)))
    assert.deepEqual(writes.map(t=>t.op),['Schedule','Cancel','Recover'])
    assert.deepEqual(writes[0].targets.map(t=>t.prefix),['MC'])
    assert.deepEqual(errors,[])
    console.log('PASS offline history, planning, launch, maintenance review, cancellation and recovery. History frames',timing)
  }finally{await browser.close()}
}
run().catch(e=>{console.error(e);process.exitCode=1})
