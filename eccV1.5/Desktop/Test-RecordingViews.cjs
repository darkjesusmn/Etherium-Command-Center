'use strict'
// Run from the repo root with pwsh 7.6+, Playwright and Edge.
// Instrument the existing recorder fixture in memory, leaving its assertions intact.
const fs=require('node:fs'),path=require('node:path'),assert=require('node:assert/strict')
const {execFileSync}=require('node:child_process')
const {pathToFileURL}=require('node:url')
const {chromium}=require('playwright')
const read=name=>fs.readFileSync(path.join(__dirname,name),'utf8')
const fixture=read('Test-RecordingHistory.ps1')
  .replace('DesktopTrace.Log(level,"History","Fixture")','DesktopTrace.Log(level,"History","Fixture",level=="PERF"?42:null)')
  .replace('string checkpoint=', 'var active=Status(rec); var feed=DesktopTrace.Recent(0); string checkpoint=')
  .replace('long events=0','var stored=new List<JsonElement>(); long events=0')
  .replace('events+=doc.','stored.AddRange(doc.RootElement.GetProperty("journal.events").Clone().EnumerateArray()); events+=doc.')
  .replace('void Check(', 'var snapshots=new List<JsonElement>(); void Check(')
  .replace('var history=status.', 'snapshots.Add(status); var history=status.')
  .replace('new {events,bytes,samples,rotation=', 'new {active,feed,stored,snapshots,events,bytes,samples,rotation=')
const data=JSON.parse(execFileSync('pwsh',['-NoProfile','-NonInteractive','-EncodedCommand',
  Buffer.from(fixture,'utf16le').toString('base64')],{cwd:path.dirname(__dirname),encoding:'utf8'}))
assert.equal(data.snapshots.length,3)
assert.deepEqual(data.feed,data.stored)
const counts=[data.events+' events',data.samples+' samples',data.bytes.toLocaleString('en-US')+' bytes']
async function run(){
  const browser=await chromium.launch({channel:'msedge',headless:true})
  try{
    const page=await browser.newPage({locale:'en-US',viewport:{width:1600,height:960}})
    page.setDefaultTimeout(5000)
    const errors=[]
    page.on('pageerror',e=>errors.push(e.message))
    // Browser preview normally refuses native log batches. Allow only that input
    // and expose the same Health callback used by the desktop timer.
    await page.route('**/*',route=>{
      const url=new URL(route.request().url())
      if(url.protocol!=='file:')return route.abort()
      if(url.pathname.endsWith('/settings.js'))return route.fulfill({contentType:'application/javascript',
        body:read('Web/settings.js').replace('async function health(){','window.testHealth=health; async function health(){')})
      if(url.pathname.endsWith('/desktop.js'))return route.fulfill({contentType:'application/javascript',
        body:read('Web/desktop.js').replace('if(!nativeProfiles||!Array.isArray(batch)','if(!Array.isArray(batch)')})
      return route.continue()
    })
    await page.goto(pathToFileURL(path.join(__dirname,'Web/index.html')).href)
    await page.evaluate(async()=>{
      window.operationRequest=async()=>({schedules:[],history:[]})
      const root=document.createElement('section')
      document.body.prepend(root)
      root.style.cssText='position:fixed;inset:0 0 auto;height:350px;z-index:1000'
      await eccOperations.mount(root,[])
      showLogs('Program')
      appendServerLogs(Array.from({length:150},(_,i)=>({text:'Scroll fixture '+i})))
    })
    const health=(recording,events=[])=>page.evaluate(async payload=>{
      window.diagnosticsRequest=async op=>op==='Health'?payload:{}
      await window.testHealth()
    },{recording,events,writer:{skipped:7}})
    const feed=page.locator('#feed')
    await feed.getByText('Scroll fixture 149',{exact:true}).waitFor()
    await feed.evaluate(el=>{el.scrollTop=-100})
    await page.locator('#latestLog').waitFor()
    await health(data.active,data.feed)
    await page.waitForFunction(n=>document.querySelector('#latestLog').textContent.endsWith('· '+n+' new'),data.feed.length)
    const entries=await feed.locator('.entry').allInnerTexts()
    for(const level of ['DEBUG','ERROR','CONTEXT','PERF']){
      assert.equal(entries.filter(text=>text.includes(level)&&text.includes('History · '+data.feed.find(e=>e.area==='History'&&e.level===level).detail+(level==='PERF'?' · 42 ms':''))).length,3,level)
    }
    assert.equal(await page.locator('#channels .selected').innerText(),'Program')
    await page.locator('#latestLog').click()
    assert.equal(await feed.evaluate(el=>el.scrollTop),0)
    const active=page.locator('.eo-recording:visible')
    assert.equal(await active.count(),1)
    for(const value of [...counts,data.active.destination,...data.active.categories])assert.ok((await active.innerText()).includes(value),value)
    assert.equal(await page.locator('.eo-row').count(),0)
    await health({...data.active,state:'Blocked',outcome:'Delayed',budgetBytes:10,retainedBytes:12,usableBytes:null})
    for(const value of ['Blocked','Budget remaining 0 bytes','disk space after reserve unknown','skipped events 7'])
      assert.ok((await active.innerText()).includes(value),value)
    assert.match(await page.locator('#recStatus').innerText(),/Blocked/)
    await health({...data.active,budgetBytes:100,retainedBytes:12,usableBytes:0})
    assert.match(await active.innerText(),/Budget remaining 88 bytes.*disk space after reserve 0 bytes/)
    assert.equal(await active.count(),1)
    await page.locator('.eo-tabs button').last().click()
    for(const [i,status] of data.snapshots.entries()){
      if(i>0){
        // A restart creates a fresh view, even when the session ID is unchanged.
        await page.reload()
        await page.evaluate(async()=>{
          window.operationRequest=async()=>({schedules:[],history:[]})
          const root=document.createElement('section')
          document.body.prepend(root)
          await eccOperations.mount(root,[])
          root.querySelector('.eo-tabs button:last-child').click()
        })
      }
      await health(status)
      await health(status)
      assert.equal(await active.count(),0)
      const row=page.locator('.eo-row')
      assert.equal(await row.count(),1)
      assert.doesNotMatch(await row.innerText(),/Budget remaining|skipped events/)
      assert.equal(await row.locator('.eo-state').innerText(),i?'Interrupted':'Stopped')
      for(const value of [...counts,data.active.destination])assert.ok((await row.innerText()).includes(value),value)
      const search=page.locator('.eo-tools input')
      await search.fill('unrelated')
      assert.equal(await row.count(),0)
      await search.fill('Diagnostic Recording')
      assert.equal(await row.count(),1)
    }
    assert.deepEqual(errors,[])
    console.log(JSON.stringify({counts,program:data.feed.length,stopped:1,restarts:2,edge:browser.version()}))
  }finally{await browser.close()}
}
run().catch(e=>{console.error(e);process.exitCode=1})
