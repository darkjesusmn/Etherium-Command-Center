'use strict'
// Offline browser exercise. The in-memory bridge owns both revisions.
const {chromium}=require('playwright')
const path=require('node:path'),assert=require('node:assert/strict')
const {pathToFileURL}=require('node:url')
const fixture=require('./Test-Phase8Library.cjs')
const fileId='f'.repeat(64),revision='a'.repeat(64),historyId='b'.repeat(32),target='c'.repeat(64)
const original='motd=Survival\nmax-players=14\nview-distance=10\n'
const restored=original.replace('distance=10','distance=8')
function configFixture({fileId,revision,historyId,target,original,restored}){
  const file={fileId,name:'server.properties',folder:''}
  const summary='Only line 3 changed. Values hidden.'
  const current={...file,revision,text:original,encoding:'UTF-8',eol:'LF'}
  let attempt=0
  window.mockConfig=(type,profile)=>{
    if(type==='config.list')return {files:[file]}
    if(type==='config.read')return {document:{...current}}
    if(type==='config.history')return {document:{items:Array.from({length:window.copyCount??1},(_,i)=>({
      id:i?String(i).padStart(32,'0'):historyId,actor:i%2?'LAN Reviewer':'Desktop Demo',
      utc:new Date(Date.UTC(2026,11,22,16,30-i)).toISOString(),reason:i%2?'LAN edit':'Raw edit',summary
    })),skipped:0}}
    if(type==='config.preview')return {document:{target,unchanged:false,validation:'File integrity verified.',summary}}
    if(type==='config.revert'){
      if(++attempt===1)return {error:'Simulated restore failure.'}
      current.revision=target
      current.text=restored
      return {document:{...current}}
    }
    return {error:'Unexpected editor request.'}
  }
}
;(async()=>{
  const browser=await chromium.launch({channel:'msedge',headless:true,args:['--disable-background-networking']})
  try{
    const page=await browser.newPage({viewport:{width:1600,height:1000}})
    await page.route('**/*',r=>r.request().url().startsWith('file://')?r.continue():r.abort())
    const errors=[]
    page.on('pageerror',e=>{errors.push(e.message);console.error(e.message)})
    page.setDefaultTimeout(4500)
    await page.addInitScript(fixture)
    await page.addInitScript(configFixture,{fileId,revision,historyId,target,original,restored})
    await page.goto(pathToFileURL(path.join(__dirname,'Web/index.html')).href+'#mc/config-editor')
    await page.waitForFunction(()=>window.eccProfilesLoaded===true)
    await page.evaluate(()=>document.querySelector('header strong').textContent='Offline fixture')
    const editor=page.locator('.window[data-name="Config Editor"]')
    const raw=editor.getByLabel('Raw file')
    const open=editor.getByRole('button',{name:'History',exact:true})
    const history=page.locator('.cfgHistory')
    const revisionButton=history.locator('.cfgRevision')
    const restore=history.locator('.cfgRestore')
    const capture=async name=>{
      if(process.argv.includes('--screenshot'))await page.screenshot({path:path.join(__dirname,'Host/obj/phase8-history-'+name+'.png')})
    }
    const messages=op=>page.evaluate(op=>calls.filter(c=>c.type==='config.'+op).map(c=>c.profile),op)
    await editor.locator('.cfgFile').click()
    assert.equal(await raw.inputValue(),original)
    await raw.fill(original+'# Draft')
    if(await open.isEnabled())await open.click()
    assert.equal(await history.isVisible(),false)
    assert.equal((await messages('history')).length,0)
    assert.equal(await raw.inputValue(),original+'# Draft')
    await raw.fill(original)
    await open.click()
    await revisionButton.waitFor()
    assert(await restore.isDisabled())
    assert.match(await history.innerText(),/Desktop Demo/)
    const preview=async()=>{
      await revisionButton.click()
      await history.getByText(/File integrity verified/).first().waitFor()
      assert(await restore.isEnabled())
      assert.doesNotMatch(await history.innerText(),/view-distance|motd=|max-players/)
    }
    await preview()
    assert(await history.evaluate(d=>d.scrollWidth<=d.clientWidth+1&&d.querySelector('.cfgRevision').scrollWidth<=d.querySelector('.cfgRevision').clientWidth+1))
    await page.mouse.move(0,0)
    await page.waitForTimeout(180)
    if(process.argv.includes('--screenshot'))await page.screenshot({path:path.join(__dirname,'Host/obj/phase8-history.png')})
    assert.equal((await messages('revert')).length,0)
    await restore.click()
    await history.getByText(/Simulated restore failure/).waitFor()
    await capture('failure')
    assert.equal(await raw.inputValue(),original)
    assert(await restore.isDisabled())
    await preview()
    await restore.click()
    await history.waitFor({state:'hidden'})
    assert.equal(await raw.inputValue(),restored)
    const attempts=await messages('revert')
    assert.equal(attempts.length,2)
    for(const data of attempts){
      for(const [key,value] of Object.entries({fileId,revision,historyId,target,confirm:true,prefix:'MC',profileRevision:'test-MC'}))assert.equal(data[key],value,key)
      assert(!Object.hasOwn(data,'text'))
    }
    assert.equal((await messages('preview')).length,2)
    assert.equal((await messages('save')).length,0)
    await page.setViewportSize({width:1024,height:720})
    await page.evaluate(()=>{
      window.copyCount=100
      const bridge=window.chrome.webview,send=bridge.postMessage
      bridge.postMessage=m=>{
        if(m.type==='config.preview')window.releasePreview=()=>{bridge.postMessage=send;send(m)}
        else send(m)
      }
    })
    await open.click()
    assert.equal(await revisionButton.count(),100)
    await revisionButton.last().click()
    await history.getByText('Checking recovery copies…').waitFor()
    assert(await restore.isDisabled())
    await capture('busy')
    await page.evaluate(()=>window.releasePreview())
    await history.getByText(/File integrity verified/).waitFor()
    await history.locator('.cfgVersions').evaluate(e=>e.scrollTop=0)
    assert.match(await history.locator('.cfgReview strong').textContent(),/LAN Reviewer/)
    assert(await history.evaluate(d=>[d,d.querySelector('.cfgVersions'),...d.querySelectorAll('.cfgRevision')].every(e=>e.scrollWidth<=e.clientWidth+1)&&d.querySelector('footer').getBoundingClientRect().bottom<=innerHeight))
    await capture('compact')
    await page.keyboard.press('Escape')
    await history.waitFor({state:'hidden'})
    await page.evaluate(()=>window.copyCount=0)
    await open.click()
    await history.getByText(/No recovery copies yet/).waitFor()
    assert(await restore.isDisabled())
    assert.equal((await messages('revert')).length,2)
    assert.equal(await raw.inputValue(),restored)
    assert.deepEqual(await page.evaluate(()=>[...new Set(calls.filter(c=>c.area==='Config Editor').map(c=>c.level))].sort()),['CONTEXT','DEBUG','ERROR','PERF'])
    assert.deepEqual(errors,[])
    console.log('PASS mock Config Editor history, dirty draft refusal, redacted preview, confirmed failure retention, re-preview and restore.')
  }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1})
