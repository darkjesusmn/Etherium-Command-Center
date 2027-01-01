'use strict'
// Offline browser exercise. Even legacy metadata cannot trigger a restore.
const {chromium}=require('playwright')
const path=require('node:path'),assert=require('node:assert/strict')
const {pathToFileURL}=require('node:url')
const fixture=require('./Test-Phase8Library.cjs')
const fileId='f'.repeat(64),revision='a'.repeat(64)
const original='motd=Survival\nmax-players=14\nview-distance=10\n'
function configFixture({fileId,revision,original}){
  const file={fileId,name:'server.properties',folder:''}
  const current={...file,revision,text:original,encoding:'UTF-8',eol:'LF'}
  window.mockConfig=type=>{
    if(type==='config.list')return {files:[file]}
    if(type==='config.read')return {document:{...current}}
    if(type==='config.history'){
      if(window.failHistory)return {error:'Simulated history failure.'}
      return {document:{items:Array.from({length:window.copyCount??1},(_,i)=>({
        id:String(i).padStart(32,'0'),canRestore:i===0,actor:i%2?'LAN Reviewer':'Desktop Demo',
        utc:new Date(Date.UTC(2026,11,22,16,30-i)).toISOString(),reason:i%2?'LAN edit':'Raw edit',
        summary:'Only line 3 changed. Values hidden.'
      })),skipped:window.skipped??0}}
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
    await page.addInitScript(configFixture,{fileId,revision,original})
    await page.goto(pathToFileURL(path.join(__dirname,'Web/index.html')).href+'#mc/config-editor')
    await page.waitForFunction(()=>window.eccProfilesLoaded===true)
    await page.evaluate(()=>document.querySelector('header strong').textContent='Offline fixture')
    const editor=page.locator('.window[data-name="Config Editor"]')
    const raw=editor.getByLabel('Raw file')
    const open=editor.getByRole('button',{name:'History',exact:true})
    const history=page.locator('.cfgHistory')
    const rows=history.locator('.cfgRevision')
    const close=history.getByRole('button',{name:'Close'})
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
    await rows.waitFor()
    assert.match(await history.innerText(),/Desktop Demo/)
    assert.doesNotMatch(await history.innerText(),/view-distance|motd=|max-players/)
    assert.equal(await history.locator('button').count(),1)
    await rows.click()
    assert.equal((await messages('preview')).length,0)
    await close.click()
    await page.setViewportSize({width:1024,height:720})
    await page.evaluate(()=>{
      window.copyCount=100
      window.skipped=1
      const bridge=window.chrome.webview,send=bridge.postMessage
      bridge.postMessage=m=>{
        if(m.type==='config.history')window.releaseHistory=()=>{bridge.postMessage=send;send(m)}
        else send(m)
      }
    })
    await open.click()
    await history.getByText('Checking change records…').waitFor()
    await capture('busy')
    await page.evaluate(()=>window.releaseHistory())
    await rows.last().waitFor()
    assert.equal(await rows.count(),100)
    assert.match(await rows.last().innerText(),/LAN Reviewer/)
    assert.match(await history.innerText(),/Some records could not be read/)
    assert(await history.evaluate(d=>[d,d.querySelector('.cfgVersions'),...d.querySelectorAll('.cfgRevision')].every(e=>e.scrollWidth<=e.clientWidth+1)&&d.querySelector('footer').getBoundingClientRect().bottom<=innerHeight))
    await capture('compact')
    await page.keyboard.press('Escape')
    await history.waitFor({state:'hidden'})
    await page.evaluate(()=>{window.copyCount=0;window.skipped=0})
    await open.click()
    await history.getByText(/No change records/).waitFor()
    await close.click()
    await page.evaluate(()=>window.failHistory=true)
    await open.click()
    await history.getByText(/Simulated history failure/).waitFor()
    await close.click()
    for(const action of ['preview','revert','save'])assert.equal((await messages(action)).length,0)
    assert.equal(await raw.inputValue(),original)
    assert.deepEqual(errors,[])
    console.log('PASS Config Editor history, dirty draft, legacy metadata, 100 rows, empty, partial, failed, zero content or restore requests.')
  }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1})
