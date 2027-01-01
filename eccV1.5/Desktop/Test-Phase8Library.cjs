'use strict'
// Isolated desktop UI with an in-memory WebView bridge. No server or profile files.
const {chromium}=require('playwright')
const path=require('node:path'),assert=require('node:assert/strict')
const {pathToFileURL}=require('node:url')
function fixture(){
  // Keep one identity for a simulated process across status polls. Recomputing
  // started on every poll incorrectly invalidates in-flight maintenance reviews.
  const started=Date.now()-300000
  window.eccProfileStore=true
  const host=window.chrome.webview=new EventTarget()
  window.calls=[]
  const rows=[
    ['mc','MC','Survival','ready'],['pz','PZ','Knox County','optional'],
    ['vh','VH','Meadows','ready'],['hy','HY','Orbis','pending'],
    ['pw','PW','Palpagos','blocked'],['sf','SF','Northern Forest','ready'],
    ['dz','DZ','Navezgane','mismatch'],['spt','SPT','SPT / Tushanka','ready']
  ].map(([id,prefix,profile,severity])=>({id,prefix,profile,severity,revision:'test-'+prefix,
    directory:'C:\\Fixture\\'+prefix,args:'omitted-fixture-args',boot:true,capacity:14}))
  const messages={ready:'No missing requirements found.',optional:'Command credential missing.',pending:'Config pending first launch.',blocked:'Launcher missing.',mismatch:'Command ports differ.'}
  host.postMessage=({type,requestId,profile,level,area,durationMs,description})=>{
    calls.push({type,level,area,profile,durationMs,description,phase:window.framePhase})
    if(type==='desktop.diagnostic'||!requestId)return
    const reply={requestId,result:{},layouts:{},servers:[],ok:true}
    if(type==='settings.request')reply.result.values={Theme:'High Contrast'}
    if(type==='profiles.list')Object.assign(reply,{profiles:rows,defaults:[],issues:window.fixtureIssues||[]})
    if(type==='profiles.join')Object.assign(reply,{profile,detail:{addresses:['192.0.2.10'],port:25565,source:'Offline example',joinPassword:'None'}})
    if(type==='server.status'&&!window.mockConfig)reply.servers=rows.slice(0,2).map((p,i)=>({...p,online:true,pid:(window.fixturePid?.[p.prefix]??(1200+i)),started}))
    if(type.startsWith('config.')&&window.mockConfig)Object.assign(reply,window.mockConfig(type,profile))
    if(type==='profiles.verify'){
      const {severity}=rows.find(p=>p.prefix===profile.prefix)
      reply.profile=profile
      reply.detail={severity,message:messages[severity],findings:[{severity,message:messages[severity],action:severity==='blocked'?'launcher':'verify'}]}
    }
    if(type==='profiles.recoveries')reply.copies=[]
    if(type==='profiles.create'){
      reply.profile={...profile,revision:'created',severity:rows.length===8?'ready':'blocked'}
      rows.push(reply.profile)
    }
    if(type==='profiles.remove')reply.error='Simulated write failure.'
    const send=()=>host.dispatchEvent(new MessageEvent('message',{data:reply}))
    if(type==='profiles.verify'&&profile.prefix===window.holdPrefix){
      window.releaseCheck=()=>{window.holdPrefix=null;delete window.releaseCheck;send()}
      return
    }
    queueMicrotask(send)
  }
}
function sampleFrames(){
  const start=performance.now()
  let last,frame
  window.framePhase='startup'
  const gaps={startup:[]}
  function tick(t){
    if(last!==undefined)gaps[window.framePhase].push(t-last)
    last=t
    frame=requestAnimationFrame(tick)
  }
  frame=requestAnimationFrame(tick)
  window.markPhase=name=>new Promise(resolve=>{
    requestAnimationFrame(()=>{
      window.framePhase=name
      gaps[name]=[]
      resolve()
    })
  })
  const round=n=>+n.toFixed(2)
  window.frameReport=()=>{
    cancelAnimationFrame(frame)
    return {loadMs:round(performance.getEntriesByType('navigation')[0].loadEventEnd-start),
      phases:Object.entries(gaps).map(([phase,values])=>{
        const actions=calls.filter(c=>c.phase===phase&&c.area==='Profiles'&&c.level==='PERF')
        values.sort((a,b)=>a-b)
        const longest=actions.sort((a,b)=>b.durationMs-a.durationMs)[0]
        return {phase,n:values.length,p95:round(values[Math.ceil(values.length*.95)-1]||0),
          peak:round(values.at(-1)||0),over16_67ms:values.filter(v=>v>16.67).length,over20ms:values.filter(v=>v>20).length,
          maxProfileMs:round(longest?.durationMs||0),action:longest?.description||''}
      })}
  }
}
module.exports=fixture
if(require.main===module)(async()=>{
  const browser=await chromium.launch({channel:'msedge',headless:true,args:['--disable-background-networking']})
  try{
    const page=await browser.newPage({viewport:{width:1600,height:1000}})
    await page.route('**/*',r=>r.request().url().startsWith('file://')?r.continue():r.abort())
    const errors=[]
    page.on('pageerror',e=>{errors.push(e.message);console.error(e.message)})
    page.setDefaultTimeout(4500)
    await page.addInitScript(fixture)
    await page.addInitScript(sampleFrames)
    await page.goto(pathToFileURL(path.join(__dirname,'Web/index.html')).href)
    await page.waitForFunction(()=>window.eccProfilesLoaded===true)
    const navButton=name=>page.locator('main>nav button').filter({hasText:name}).first()
    const nav=name=>navButton(name).click()
    const pageRoot=page.locator('#profilesLibrary')
    const click=name=>pageRoot.getByRole('button',{name,exact:true}).click()
    const rows=page.locator('.pl-row:visible')
    const logs=()=>page.locator('#feed').boundingBox()
    const before=await logs()
    const mark=async name=>{
      await page.waitForTimeout(180)
      await page.evaluate(name=>window.markPhase(name),name)
    }
    await page.waitForTimeout(850)
    const profileButton=await navButton('Profiles').boundingBox()
    await mark('dashboard idle')
    await mark('dashboard input')
    await nav('Dashboard')
    if(process.argv.includes('--compare')){
      await mark('first navigation')
      await nav('Operations')
      await mark('back')
      await nav('Dashboard')
    }
    await mark('open library')
    await page.mouse.click(profileButton.x+profileButton.width/2,profileButton.y+profileButton.height/2)
    await mark('verify layout')
    assert.equal(await rows.count(),8)
    assert.equal(await page.isVisible('#profileWizard'),false)
    assert.deepEqual(await logs(),before)
    await mark('automatic verification')
    await page.waitForFunction(()=>document.querySelector('.pl-summary').textContent.includes('8 reviewed'))
    assert.equal(await page.locator('.pl-info [data-severity=ready]').count(),4)
    assert.equal(await page.evaluate(()=>calls.filter(c=>c.type==='profiles.verify').length),8)
    await mark('select profile')
    await rows.nth(4).click()
    await mark('filter and sort')
    await page.selectOption('#librarySort','prefix')
    await page.selectOption('#libraryFilter','review')
    await page.waitForFunction(()=>document.querySelector('.pl-count').textContent==='4 / 8')
    await page.selectOption('#libraryFilter','all')
    await page.selectOption('#librarySort','default')
    await mark('library idle')
    await page.mouse.move(0,0)
    await page.evaluate(()=>document.querySelector('header strong').textContent='Offline fixture')
    await mark('return dashboard')
    await nav('Dashboard')
    await mark('reopen library')
    await nav('Profiles')
    await page.waitForTimeout(200)
    const timing=await page.evaluate(()=>frameReport())
    console.log('Offline frame intervals in ms, page load',timing.loadMs)
    console.table(timing.phases)
    if(process.argv.includes('--timing-only'))return
    assert(await page.evaluate(()=>document.querySelector('.pl-list').scrollHeight<=document.querySelector('.pl-list').clientHeight+1))
    const capture=async(suffix='')=>{
      if(!process.argv.includes('--screenshot'))return
      await page.mouse.move(0,0)
      await page.waitForTimeout(200)
      await page.screenshot({path:path.join(__dirname,'Host/obj/phase8-library'+suffix+'.png')})
    }
    await capture()
    for(const [width,height] of [[1366,768],[1024,720],[850,680],[1600,1000]]){
      await page.setViewportSize({width,height})
      assert(await page.evaluate(()=>profilesPage.scrollWidth<=profilesPage.clientWidth+1&&
        document.querySelector('.pl-list').scrollWidth<=document.querySelector('.pl-list').clientWidth+1&&
        profilesPage.getBoundingClientRect().bottom<=document.querySelector('#feed').getBoundingClientRect().top))
      if(width===850){
        assert(await page.evaluate(()=>document.querySelector('.pl-details .ecc-finding button').getBoundingClientRect().bottom<=
          document.querySelector('.pl-details').getBoundingClientRect().bottom))
        await capture('-compact')
      }
    }
    await click('Recheck files')
    await page.evaluate(()=>window.holdPrefix='PW')
    await click('Verify all')
    await page.waitForFunction(()=>typeof window.releaseCheck==='function')
    assert.equal(await page.locator('.pl-row [data-severity=checking]').count(),1)
    assert.match(await page.locator('.pl-summary').textContent(),/Palpagos.*4 of 8/)
    assert.equal(await page.locator('.pl-list').getAttribute('aria-busy'),'true')
    for(const name of ['Verify all','Recheck files','Rename prefix','Remove','Verify'])
      assert(await pageRoot.getByRole('button',{name,exact:true}).isDisabled(),name)
    await capture('-busy')
    await page.evaluate(()=>window.releaseCheck())
    await page.waitForFunction(()=>document.querySelector('.pl-summary').textContent.includes('8 reviewed'))
    assert.equal(await page.locator('.pl-list').getAttribute('aria-busy'),'false')
    await page.evaluate(()=>window.holdPrefix='MC')
    await click('Verify all')
    await page.waitForFunction(()=>typeof window.releaseCheck==='function')
    await nav('Dashboard')
    await nav('Profiles')
    await page.evaluate(()=>window.releaseCheck())
    assert.equal(await page.locator('[data-severity=checking]').count(),0)
    assert(await pageRoot.getByRole('button',{name:'Verify all'}).isEnabled())
    const search=pageRoot.locator('[type=search]')
    await search.fill('orbis')
    await page.waitForFunction(()=>document.querySelector('.pl-count').textContent==='1 / 8')
    assert.match(await rows.first().innerText(),/Hytale/)
    await search.fill('')
    await page.selectOption('#libraryFilter','review')
    await page.waitForFunction(()=>document.querySelector('.pl-count').textContent==='4 / 8')
    await page.selectOption('#libraryFilter','all')
    await page.selectOption('#librarySort','prefix')
    await page.waitForFunction(()=>document.querySelector('.pl-row b').textContent==='DZ')
    await rows.first().click()
    await click('Verify')
    await page.waitForFunction(()=>document.querySelector('.pl-summary').textContent.includes('1 reviewed'))
    await click('Export')
    const payload=await page.evaluate(()=>calls.find(c=>c.type==='profiles.export').profile)
    assert.equal(payload.filename,'DZ.ecc-profile.json')
    assert.doesNotMatch(payload.template,/Fixture|args|boot|password|credential|directory|address/i)
    const template=JSON.parse(payload.template)
    assert.equal(template.settings.capacity,14)
    const importFile=async data=>pageRoot.locator('[type=file]').setInputFiles({name:'test.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify(data))})
    for(const profile of ['C:/private/file','subfolder\\secret','/rooted','Bad\u0085name']){
      await page.evaluate(()=>document.querySelector('#profilesLibrary output').textContent='')
      await importFile({...template,profile})
      await page.waitForFunction(()=>document.querySelector('#profilesLibrary output').textContent.includes('without file paths'))
      assert.equal(await page.isVisible('#profileWizard'),false)
    }
    const exportsBefore=await page.evaluate(()=>calls.filter(c=>c.type==='profiles.export').length)
    await page.evaluate(()=>profiles.find(p=>p.prefix==='DZ').profile='C:/private/file')
    await click('Export')
    assert.equal(await page.evaluate(()=>calls.filter(c=>c.type==='profiles.export').length),exportsBefore)
    await page.evaluate(()=>profiles.find(p=>p.prefix==='DZ').profile='Navezgane')
    await importFile({...template,settings:{...template.settings,auto:'false'}})
    await page.waitForFunction(()=>document.querySelector('#profilesLibrary output').textContent.includes('auto setting'))
    assert.equal(await page.isVisible('#profileWizard'),false)
    for(let i=0;i<8;i++){
      await rows.nth(i).click()
      await click('Export')
      const exported=await page.evaluate(()=>calls.filter(c=>c.type==='profiles.export').at(-1).profile)
      const t=JSON.parse(exported.template)
      assert.equal(exported.filename,t.prefix+'.ecc-profile.json')
      assert.doesNotMatch(exported.template,/Fixture|args|boot|password|credential|directory|address/i)
      await importFile(t)
      await page.locator('#profileWizard').waitFor()
      assert.equal(await page.locator('#profileWizard [name=profile]').inputValue(),t.profile)
      assert.equal(await page.locator('#profileWizard [name=port]').inputValue(),String(t.settings.port))
      assert.equal(await page.locator('#profileWizard [name=directory]').inputValue(),'')
      await page.locator('#profileWizard').getByRole('button',{name:'Close'}).click()
      await page.getByRole('button',{name:'Discard profile',exact:true}).click()
    }
    await rows.first().click()
    await importFile({...template,settings:{...template.settings,args:'bad'}})
    await page.waitForFunction(()=>document.querySelector('#profilesLibrary output').textContent.includes('Unexpected'))
    assert.equal(await page.isVisible('#profileWizard'),false)
    const wizard=page.locator('#profileWizard')
    for(const duplicate of [false,true]){
      if(duplicate)await click('Duplicate')
      else await importFile(template)
      await wizard.waitFor()
      assert.equal(await wizard.locator('[name=directory]').inputValue(),'')
      assert.equal(await wizard.locator('[name=profile]').inputValue(),duplicate?'Navezgane copy':'Navezgane')
      assert.notEqual(await wizard.locator('[name=prefix]').inputValue(),'DZ')
      // An imported template retains its original name. Use a unique name
      // when the source profile is already present in this same library.
      if(!duplicate)await wizard.locator('[name=profile]').fill('Imported Navezgane')
      await wizard.locator('[name=directory]').fill('C:\\Disposable')
      for(let i=0;i<4;i++)await wizard.locator('[type=submit]').click()
      await wizard.locator('[type=submit]').click()
      if(duplicate){
        await wizard.getByText('Launcher missing.',{exact:true}).waitFor()
        await wizard.getByRole('button',{name:'Done'}).click()
      }
      await wizard.waitFor({state:'hidden'})
      await nav('Profiles')
    }
    assert.equal(await rows.count(),10)
    assert.equal(await page.evaluate(()=>calls.filter(c=>c.type==='profiles.create'&&!c.profile.boot).length),2)
    await page.evaluate(()=>window.fixtureIssues=[{file:'Survival-backup.json',message:'Duplicate profile prefix. Give each profile a unique prefix.'}])
    await click('Recheck files')
    // Actions are also disabled during the pending read. Wait for the result
    // before asserting the completed error state on a busy test machine.
    await pageRoot.locator('output').filter({hasText:/1 file needs attention/}).waitFor()
    assert.equal(await page.locator('.pl-info [data-severity=untested]').count(),10)
    assert(await pageRoot.getByRole('button',{name:'＋ Create profile'}).isDisabled())
    assert(await pageRoot.getByRole('button',{name:'Import',exact:true}).isDisabled())
    assert(await pageRoot.getByRole('button',{name:'Rename prefix'}).isDisabled())
    assert(await pageRoot.getByRole('button',{name:'Duplicate'}).isDisabled())
    assert.match(await pageRoot.locator('output').textContent(),/1 file needs attention/)
    await capture('-error')
    await page.evaluate(()=>window.fixtureIssues=[])
    await click('Recheck files')
    await click('＋ Create profile')
    assert(await wizard.locator('.wGames').isVisible())
    await wizard.getByRole('button',{name:'Close'}).click()
    await click('Recovery copies')
    await page.getByText('No local recovery copies available.').waitFor()
    await rows.nth(2).click()
    await click('Remove')
    await page.getByRole('button',{name:'Cancel',exact:true}).click()
    assert.equal(await page.evaluate(()=>calls.filter(c=>c.type==='profiles.remove').length),0)
    await click('Remove')
    await page.getByRole('button',{name:'Remove profile & reload'}).click()
    await page.getByText('Simulated write failure.').waitFor()
    assert.equal(await rows.count(),10)
    await click('Edit profile')
    const editor=page.locator('.window[data-name="Profile Editor"]')
    await editor.waitFor()
    await editor.evaluate(el=>el.dataset.test='preserved')
    await nav('Profiles')
    await click('Edit profile')
    assert.equal(await editor.getAttribute('data-test'),'preserved')
    await nav('Dashboard')
    assert.equal(await page.isVisible('#profilesLibrary'),false)
    assert.deepEqual(await page.evaluate(()=>[...new Set(calls.filter(c=>c.area==='Profiles').map(c=>c.level))].sort()),['CONTEXT','DEBUG','ERROR','PERF'])
    assert.deepEqual(errors,[])
    console.log('PASS 8 mock profiles, offline checks, search/filter/sort, import/duplicate creation, redacted export, remove cancellation/failure, editor retention, log bounds and diagnostics.')
  }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1})
