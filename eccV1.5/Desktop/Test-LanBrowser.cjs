const assert=require('node:assert/strict')
const path=require('node:path')
const {chromium}=require('playwright')
const fs=require('node:fs')
const web=name=>fs.readFileSync(path.join(__dirname,'Web',name),'utf8')
const desktop=web('index.html').replace(/<script defer src="(?:browser|settings)-preview.js"><\/script>/g,'')
  .replace('<script defer src="diagnostics.js">','<script defer src="lan-session.js"></script><script defer src="diagnostics.js">')
  .replace('</body>','<template id="lanControls">'+web('remote.html').split('<body>')[1].split('</body>')[0]+'</template></body>')
const assets=new Set([...desktop.matchAll(/(?:href|src)="([\w-]+\.(?:css|js|svg))"/g)].map(m=>m[1]))
const nav=(page,name)=>page.locator('main>nav button[data-tip="'+name+'"]')
async function overview(page){
  await page.waitForURL('**/desktop')
  await page.waitForSelector('#fleet tr')
  assert.equal(await page.locator('script[src$="-preview.js"]').count(),0)
}
async function session(page,selector){
  if(!await page.locator('#accountMenu').evaluate(menu=>menu.open))await page.click('#accountMenu summary')
  await page.click('#sessionBar '+selector)
}
async function game(page,prefix){
  await page.locator('main>nav .game').filter({hasText:new RegExp('^'+prefix+'$')}).click()
  await page.waitForSelector('#desk:not([hidden])')
}
async function capture(page,name){
  if(process.env.ECC_CAPTURE_PARITY==='1')await page.screenshot({animations:'disabled',path:path.join(__dirname,'..','Docs','Phase14-Review','Shared-LAN-'+name+'.png')})
}
async function tool(page,name){
  await page.locator('#shortcuts button').filter({hasText:new RegExp('^'+name+'$')}).click()
  const win=page.locator('#desk .window[data-name="'+name+'"]')
  await win.waitFor()
  return win
}
// Compare the real UI loaded via both entry points, using only disposable data.
async function compareTools(browser){
  const options={viewport:{width:1600,height:960},reducedMotion:'reduce'}
  const local=await browser.newPage({...options,offline:true})
  const remote=await browser.newPage(options)
  const errors=[]
  for(const page of [local,remote]){
    page.setDefaultTimeout(5000)
    page.on('pageerror',err=>errors.push(err.stack.split('\n').slice(0,2).join(' ')))
  }
  await local.addInitScript(require('./Test-Phase8Library.cjs'))
  await local.goto(require('node:url').pathToFileURL(path.join(__dirname,'Web','index.html')).href)
  await local.waitForFunction(()=>window.eccProfilesLoaded)
  const servers=await local.evaluate(()=>profiles.map(p=>({gameId:p.id,prefix:p.prefix,name:p.profile,
    game:p.name,capacity:p.capacity,revision:p.setup.revision,online:['MC','PZ'].includes(p.prefix),canLogs:true,tools:['chat','commands'],configRevision:'fixture'})))
  assert.equal(servers.length,8)
  await local.evaluate(()=>{
    const original=window.toolRequest
    window.toolRequest=(tool,p,args,...rest)=>args?.operation==='Inspect'?
      Promise.resolve({result:{pz:{mods:[]},files:[],fika:{},hytale:{},minecraft:{}}}):original(tool,p,args,...rest)
    const host=window.chrome.webview,send=host.postMessage
    host.postMessage=req=>{
      if(req.type.startsWith('config.'))window.mockConfig=()=>({files:[]})
      try{return send(req)}finally{delete window.mockConfig}
    }
  })
  const notice={id:'notice-11',level:'ERROR',stamp:Date.now(),source:'Program',text:'Global Settings · Save · request 11 · Fixture save declined.'}
  await remote.route('**/*',route=>{
    const url=new URL(route.request().url()),name=url.pathname.slice(1)
    if(url.origin!=='https://ecc.test')return route.abort()
    if(name==='desktop')return route.fulfill({contentType:'text/html',body:desktop})
    if(name==='lan-session.js')return route.fulfill({contentType:'application/javascript',body:web('remote.js')})
    if(assets.has(name))return route.fulfill({path:path.join(__dirname,'Web',name)})
    if(name==='api/status')return route.fulfill({json:{ok:true,ecc:true,username:'fixture',role:'Owner',
      workspaceDevice:'fixture',metrics:{samples:[]},showLogs:true,canJournal:true,servers,logs:[notice],theme:'ECC Original'}})
    if(name==='api/journal')return route.fulfill({json:{ok:true,events:[notice]}})
    if(name==='api/config')return route.fulfill({json:{files:[]}})
    if(name==='api/workspace'){
      const {prefix}=route.request().postDataJSON()
      const revision=servers.find(s=>s.prefix===prefix)?.revision
      return route.fulfill({json:{ok:true,view:{revision,version:'fixture',protocols:['PID'],tabs:['Commands','Items','Vehicles','Modded'],players:[],commands:[],items:[],facts:[]}}})
    }
    return route.fulfill({status:204})
  })
  await remote.goto('https://ecc.test/desktop')
  await overview(remote)
  await remote.locator('#channels button').filter({hasText:'Program'}).first().click()
  await remote.locator('[data-journal-request]').first().click({timeout:4000})
  const journal=remote.locator('.ecc-journal')
  await journal.getByText(notice.text,{exact:true}).waitFor({timeout:3000})
  await journal.getByRole('button',{name:'Close',exact:true}).click()
  await nav(remote,'Performance').click()
  const tabs=remote.locator('.pf-switch:visible button')
  for(const name of ['AI Metrics','History','Resource planning']){
    await tabs.filter({hasText:name}).first().click()
    assert.ok(await remote.locator('[data-view="'+name+'"]:visible').count(),name)
  }
  await nav(remote,'Dashboard').click()
  const compared=new Set()
  for(const {prefix} of servers){
    const inspect=async page=>page.evaluate(prefix=>{
      switchDesktop(profiles.find(p=>p.prefix===prefix))
      return Array.from(document.querySelectorAll('#shortcuts [data-shortcut]'),b=>[
        b.dataset.shortcut,b.offsetWidth,b.offsetHeight,b.querySelector('svg')?.innerHTML])
    },prefix)
    const expected=await inspect(local)
    assert(expected.length>=7,prefix)
    assert.deepEqual(await inspect(remote),expected,prefix+' shortcut names, artwork and sizes')
    for(const [name] of expected){
      if(compared.has(name))continue
      const frame=page=>page.evaluate(name=>{
        bringTool(name)
        const w=Array.from(document.querySelectorAll('#desk .window')).find(el=>el.dataset.name===name)
        const title=w.querySelector('.winhead')
        return [w.offsetWidth,w.offsetHeight,title.offsetHeight,title.textContent,title.querySelector('svg')?.innerHTML,
          Array.from(title.querySelectorAll('button'),b=>b.dataset.tip)]
      },name)
      assert.deepEqual(await frame(remote),await frame(local),prefix+' '+name)
      compared.add(name)
    }
    // Allow asynchronous profile reads to settle before comparing the inner surfaces.
    await remote.waitForFunction(()=>!document.querySelector('#desk')?.innerText.includes('Checking saved settings'))
    const surfaces=page=>page.evaluate(()=>Array.from(document.querySelectorAll('#desk .window'),w=>{
      const body=w.querySelector('.content')||w
      const style=getComputedStyle(body)
      return [w.dataset.name,...['.eccEditor','.nativeCfg','.gt-native'].map(cls=>body.matches(cls)),
        style.display,style.fontFamily,style.fontSize,style.padding,style.borderRadius]
    }))
    const a=await surfaces(remote),b=await surfaces(local)
    assert.equal(a.length,b.length)
    for(const [i,row] of a.entries())assert.deepEqual(row,b[i],prefix+' '+row[0]+' tool surface')
  }
  if(errors.length)console.log([...new Set(errors)])
  assert.deepEqual(errors,[])
  await local.close()
  await remote.close()
  console.log('PASS 8 desktop/LAN shortcut sets and '+compared.size+' distinct window frames')
}
async function scopedBrowser(browser){
  const page=await browser.newPage({hasTouch:true,viewport:{width:1180,height:860}})
  page.setDefaultTimeout(6000)
  const errors=[],checks=[],writes=[],dialogs=[]
  page.on('pageerror',e=>errors.push(e.message))
  page.on('dialog',d=>{dialogs.push(d.type());return d.accept()})
  let role='Observer',revoked=false,fail=true
  const prefs={avatar:'fox',theme:'ECC Original',compact:false}
  await page.route('**/*',route=>{
    const req=route.request(),url=new URL(req.url()),name=url.pathname.slice(1)
    if(url.origin!=='https://ecc.test')return route.abort()
    const json=view=>route.fulfill({json:{ok:true,view}})
    if(name==='ecc')return route.fulfill({path:path.join(__dirname,'Web','remote.html')})
    if(name==='desktop')return route.fulfill({contentType:'text/html',body:desktop})
    if(name==='lan-session.js')return route.fulfill({contentType:'application/javascript',body:web('remote.js')})
    if(assets.has(name))return route.fulfill({path:path.join(__dirname,'Web',name)})
    if(revoked)return route.fulfill({status:401})
    if(name==='api/status'){
      const verify=role==='Operator'
      return route.fulfill({json:{ok:true,ecc:true,username:'fixture',role,...prefs,logs:[],
        workspaceDevice:verify?'operator-device':null,metrics:role==='Administrator'?{samples:[]}:null,
        servers:['MC','PZ'].map(prefix=>({name:'Scoped '+prefix,prefix,gameId:prefix.toLowerCase(),online:false,
          tools:verify&&prefix==='MC'?['verify']:[],revision:verify&&prefix==='MC'?'v1':undefined}))}})
    }
    if(name==='api/workspace'){
      checks.push(req.postDataJSON())
      return json({severity:'blocked',facts:['excluded text']})
    }
    if(name==='api/account'){
      const {op,...change}=req.postDataJSON()
      if(op==='Preferences'){
        writes.push(change)
        if(fail){fail=false;return route.abort()}
        Object.assign(prefs,change)
      }
      return json(prefs)
    }
    return route.fulfill({status:204})
  })
  for(role of ['Observer','Moderator','Administrator','Operator']){
    await page.goto('https://ecc.test/desktop')
    await overview(page)
    await nav(page,'Performance').tap()
    const tabs=page.getByRole('group',{name:'Performance views'}).locator('button')
    assert.deepEqual(await tabs.allTextContents(),role==='Administrator'?['Host','Servers']:['Servers'])
    if(role==='Administrator'){
      await tabs.last().press('Enter')
      assert.equal(await page.evaluate(()=>document.activeElement.textContent),'Servers')
    }
    await nav(page,'Profiles').press('Enter')
    const all=page.locator('#profilesLibrary .pl-verify')
    if(role==='Operator')await page.locator('.pl-row [data-severity=blocked]').waitFor()
    assert.equal(await all.isEnabled(),role==='Operator')
    for(const b of ['.recheck','.pl-recover','.pl-new'])assert(await page.locator('#profilesLibrary '+b).first().isDisabled())
  }
  assert.equal(checks.length,1)
  await page.locator('.pl-lan-check').tap()
  await page.locator('.pl-row [data-severity=blocked]').waitFor()
  await page.locator('.pl-row').last().press('Enter')
  assert(await page.locator('.pl-lan-check').isDisabled())
  await page.locator('.pl-verify').press('Space')
  await page.waitForFunction(()=>document.querySelector('.pl-verify').disabled===false)
  assert.deepEqual(checks.map(c=>[c.family,c.op,c.prefix,c.args.version]),Array(3).fill(['game','verify','MC','v1']))
  assert.doesNotMatch(await page.innerText('#profilesLibrary'),/excluded text/)
  await nav(page,'Settings').tap()
  await page.locator('.gs-menu [data-page=appearance]').press('Enter')
  const compact=page.locator('.gs-body [name=Compact]')
  await compact.press('Space')
  await nav(page,'Dashboard').tap()
  await page.locator('.gs-dialog').press('Escape')
  assert(await compact.isChecked())
  prefs.theme='Inferno'
  await page.locator('.gs-save').tap()
  await page.locator('.gs-status[data-kind=error]').waitFor()
  assert(await compact.isChecked())
  await page.locator('.gs-save').press('Enter')
  await page.locator('.gs-status[data-kind=ok]').waitFor()
  assert.deepEqual(writes,[{compact:true},{compact:true}])
  assert.equal(await page.inputValue('.gs-body [name=Theme]'),'Inferno')
  await compact.press('Space')
  revoked=true
  await page.waitForSelector('#login')
  assert.deepEqual(dialogs,[])
  assert.deepEqual(errors,[])
  await page.close()
  console.log('PASS mocked Observer, Moderator, Administrator and Operator performance, offline verification, touch, keyboard, preference retry and revoked drafts')
}
async function test(){
  const browser=await chromium.launch({channel:'msedge',headless:true})
  try{
    await scopedBrowser(browser)
    await compareTools(browser)
    const context=await browser.newContext({viewport:{width:360,height:760}})
    const page=await context.newPage()
    page.setDefaultTimeout(10000)
    const errors=[],calls=[]
    page.on('pageerror',e=>errors.push(e.message))
    let failLogout=true,signed=false,control=false,revoke=false
    await page.context().route('**/*',async route=>{
      const req=route.request(),url=new URL(req.url()),name=url.pathname.slice(1)
      if(url.origin!=='https://ecc.test')return route.abort()
      if(name==='ecc')return route.fulfill({path:path.join(__dirname,'Web','remote.html')})
      if(name==='desktop')return route.fulfill({contentType:'text/html',body:desktop})
      if(name==='lan-session.js')return route.fulfill({contentType:'application/javascript',body:web('remote.js')})
      if(assets.has(name)||['remote.js','remote.css'].includes(name))return route.fulfill({path:path.join(__dirname,'Web',name)})
      if(['patch.png','branding/patch.png','branding/logo.png'].includes(name))return route.fulfill({status:204})
      assert.equal(req.method(),'POST')
      assert.equal(req.headers().authorization,undefined)
      calls.push([name,req.postDataJSON()])
      if(name==='api/timing'){
        const {counts,...measurements}=req.postDataJSON()
        assert.equal(counts.length,12)
        assert(counts.every(Number.isInteger)&&Object.values(measurements).every(Number.isFinite))
        return route.fulfill({status:204})
      }
      if(name==='api/login'){signed=true;return route.fulfill({json:{ok:true}})}
      if(name==='api/logout'&&failLogout){failLogout=false;return route.abort()}
      if(name==='api/logout'){signed=false;return route.fulfill({status:204})}
      if(name==='api/action')return route.abort()
      assert.equal(name,'api/status')
      if(!signed||revoke)return route.fulfill({status:401})
      return route.fulfill({json:{ok:true,ecc:true,username:'tester',role:'Operator',metrics:null,showLogs:true,logs:[{text:'private log',source:'MC'}],
        servers:[{name:'Private server',gameId:'mc',game:'Minecraft',prefix:'MC',revision:'r1',online:false,canControl:control,allowed:control?['start']:[],canStart:true}]}})
    })
    await page.goto('https://ecc.test/ecc')
    await page.waitForSelector('#login')
    assert.equal(await page.isChecked('#remember'),false)
    await page.fill('#username','tester')
    await page.fill('#secret',' test password ')
    await page.check('#remember')
    await page.click('#connect')
    await overview(page)
    const login=calls.find(([op])=>op==='api/login')[1]
    assert.equal(login.password,' test password ')
    assert.equal(login.remember,true)
    assert.ok(login.device)
    await game(page,'MC')
    assert(await page.isDisabled('#start'))
    assert.equal(await page.locator('#metrics .metric:visible').count(),0)
    assert.equal(await page.isVisible('#accountMenu summary'),true,'Account controls must remain reachable at phone width')
    assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true)
    control=true
    await page.reload()
    await overview(page)
    await game(page,'MC')
    await page.click('#start')
    await page.click('#confirm')
    // The action request was aborted before any acknowledgement. An accepted
    // action followed by a failed status refresh must not satisfy this check.
    const warning=page.locator('output.lanNotice.error[role="status"]')
    await warning.waitFor({state:'visible'})
    assert.equal(await warning.textContent(),'No acceptance confirmed. Delivery unknown. Check server activity before retrying.')
    await page.waitForFunction(()=>!document.querySelector('#start').disabled)
    assert.deepEqual(calls.filter(([op])=>op==='api/action'),[['api/action',{prefix:'MC',action:'start',revision:'r1'}]])
    await page.click('#start')
    revoke=true
    await page.waitForSelector('#login')
    assert.doesNotMatch(await page.locator('body').textContent(),/Private server|private log|tester/)
    assert.equal(await page.isVisible('dialog'),false)
    revoke=false
    await page.reload()
    const other=await page.context().newPage()
    await other.goto('https://ecc.test/ecc')
    await overview(other)
    await page.bringToFront()
    await overview(page)
    await session(page,'#disconnect')
    await page.getByText(/Sign-out unconfirmed|Could not confirm sign-out/).waitFor()
    assert.equal(calls.filter(([op])=>op==='api/logout').length,1)
    assert.equal(await page.isVisible('#dashboard'),false)
    await page.getByRole('button',{name:'Retry sign-out'}).click()
    await page.waitForSelector('#login')
    assert.deepEqual(calls.filter(([op])=>op==='api/logout'),[['api/logout',{}],['api/logout',{}]])
    await other.waitForSelector('#login')
    assert.equal(calls.filter(([op])=>op==='api/action').length,1,'No automatic replay after loss or revocation')
    assert.doesNotMatch(await other.locator('body').textContent(),/Private server|private log|tester/)
    assert.deepEqual(errors,[])
    console.log('PASS mocked Edge LAN sign-in, restore, controls, write failure, revoke, logout')
  }finally{await browser.close()}
}
async function drag(page,target,dx,dy){
  await target.scrollIntoViewIfNeeded()
  const box=await target.boundingBox()
  const x=box.x+box.width/2,y=box.y+box.height/2
  await page.evaluate(()=>{
    window.captured=false
    document.addEventListener('gotpointercapture',()=>window.captured=true,{once:true})
  })
  await page.mouse.move(x,y)
  await page.mouse.down()
  await page.mouse.move(x+dx,y+dy,{steps:16})
  await page.mouse.up()
  assert(await page.evaluate(()=>window.captured),'missing pointer capture')
}
async function drafts(page,prefix){
  await nav(page,'Settings').click()
  await page.locator('details:has(#lanDraft) summary').click()
  await page.selectOption('#lanDraftServer',prefix)
}
async function workspace(first,second){
  await drafts(second,'PZ')
  await second.locator('#lanDraft').tap()
  await second.fill('#lanDraft','second private draft')
  await first.bringToFront()
  await session(first,'#fullscreen')
  await first.waitForFunction(()=>!!document.fullscreenElement)
  await session(first,'#fullscreen')
  await first.waitForFunction(()=>!document.fullscreenElement)
  await drafts(first,'MC')
  await Promise.all([first.fill('#lanDraft','first private draft'),second.fill('#lanDraft','second edit')])
  await first.setInputFiles('#lanDraftFile',{name:'local.txt',mimeType:'text/plain',buffer:Buffer.from('local import')})
  await first.waitForFunction(()=>document.querySelector('#lanDraft').value.includes('local import'))
  const content=await first.inputValue('#lanDraft')
  assert.match(content,/first private draft/)
  await game(first,'MC')
  assert.equal(await second.inputValue('#lanDraft'),'second edit')
  const icon=first.locator('#shortcuts [data-shortcut="Performance"]')
  const initial=await icon.boundingBox()
  await drag(first,icon,90,0)
  assert.notEqual((await icon.boundingBox()).x,initial.x)
  await icon.press('Enter')
  const win=first.locator('#desk .window[data-name=Performance]'),bar=win.locator('.winhead')
  await win.waitFor()
  await win.evaluate(w=>w.getAnimations().forEach(a=>a.finish()))
  const before=await win.boundingBox()
  await first.evaluate(()=>{
    window.framesDuringDrag=[]
    window.sample=requestAnimationFrame(function tick(t){
      window.framesDuringDrag.push(t)
      if(window.framesDuringDrag.length<300)window.sample=requestAnimationFrame(tick)
    })
  })
  await drag(first,bar,-64,18)
  const moved=await win.boundingBox()
  assert(moved.x<before.x&&moved.y!==before.y)
  await drag(first,win.locator('.resize-edge[data-edge=se]'),-60,-40)
  const resized=await win.boundingBox()
  assert(resized.width<moved.width&&resized.height<moved.height)
  await drag(first,win.locator('.resize-edge[data-edge=w]'),-20,0)
  const widened=await win.boundingBox()
  assert(widened.x<resized.x&&widened.width>resized.width)
  const frames=await first.evaluate(()=>{cancelAnimationFrame(window.sample);return window.framesDuringDrag})
  const intervals=frames.slice(1).map((t,i)=>t-frames[i]).sort((a,b)=>a-b)
  assert(intervals.length>1)
  console.log('Loopback headless Edge drag/resize rAF intervals',intervals.length,'p95 ms',intervals[Math.ceil(intervals.length*.95)-1].toFixed(2))
  const area=await first.locator('#desk').boundingBox()
  const handle=await bar.boundingBox()
  await drag(first,bar,area.x+4-handle.x-handle.width/2,area.y+4-handle.y-handle.height/2)
  await first.locator('.tile-picker button[aria-label*="Just this app"],.tile-picker button[title*="Just this app"]').first().click()
  const snapped=await win.boundingBox()
  assert(Math.abs(snapped.x-area.x)<5&&Math.abs(snapped.y-area.y)<5)
  assert(Math.abs(snapped.width-area.width/2)<8&&Math.abs(snapped.height-area.height/2)<8)
  await first.evaluate(()=>document.documentElement.style.zoom='125%')
  await first.waitForFunction(()=>document.querySelector('#desk .window[data-name=Performance]').offsetLeft<=4)
  await first.evaluate(()=>document.documentElement.style.zoom='')
  await win.locator('[data-tip=Close]').click()
  await drafts(first,'MC')
  assert.equal(await first.inputValue('#lanDraft'),content)
  await first.locator('.gs-menu [data-page=appearance]').click()
  await first.locator('.gs-body select').first().waitFor()
  await capture(first,'Appearance')
  await first.reload()
  await overview(first)
  await drafts(first,'MC')
  assert.equal(await first.inputValue('#lanDraft'),'')
  assert.equal(await second.inputValue('#lanDraft'),'second edit')
}
async function ownerConflict(owner,errors,switchProfile=false){
  const peer=await owner.context().newPage()
  peer.setDefaultTimeout(7000)
  peer.on('pageerror',error=>errors.push(error.message))
  await peer.goto(owner.url())
  for(const page of [owner,peer]){
    await page.bringToFront()
    await game(page,'MC')
    await tool(page,'Config Editor')
    await page.fill('#desk .nativeCfg .cfgSettings input[aria-label="max-players"]',page===owner?'12':'13')
    if(page===owner)await capture(page,'Config')
    assert(await page.locator('#desk .nativeCfg [data-action=history]').isHidden())
    assert.doesNotMatch(await page.innerText('body'),/CANARY/)
  }
  await owner.bringToFront()
  if(switchProfile){
    await game(owner,'PZ')
    assert.equal(await owner.locator('#desk .nativeCfg').count(),0)
    // Let the status poll run while MC's desktop is detached.
    await owner.waitForResponse(response=>response.url().endsWith('/api/status')&&response.ok())
    await game(owner,'MC')
    const restored=owner.locator('#desk .nativeCfg .cfgSettings input[aria-label="max-players"]')
    assert.equal(await restored.inputValue(),'12')
  }
  await owner.locator('#desk .nativeCfg [data-action=raw]').click()
  const source=owner.locator('#desk .nativeCfg textarea')
  assert.equal(await source.inputValue(),'max-players=12')
  await source.fill('rcon.password=CANARY')
  await owner.click('#desk .nativeCfg [data-action=save]')
  await owner.waitForSelector('#desk .nativeCfg output:has-text("original order")')
  await source.fill('max-players=12')
  await owner.click('#desk .nativeCfg [data-action=save]')
  await owner.waitForSelector('#desk .nativeCfg output:has-text("Saved to disk")')
  await peer.bringToFront()
  const conflict=peer.waitForResponse(r=>r.url().endsWith('/api/config')&&r.request().postDataJSON().op==='save')
  await peer.click('#desk .nativeCfg [data-action=save]')
  assert.equal((await conflict).status(),409)
  await peer.waitForSelector('#desk .nativeCfg output:has-text("reload")')
  assert.equal(await peer.inputValue('#desk .nativeCfg .cfgSettings input'),'13')
  await peer.locator('#desk .nativeCfg [data-action=reset]').click()
  await peer.waitForSelector('#desk .nativeCfg output:has-text("Reload again")')
  await peer.locator('#desk .nativeCfg [data-action=reset]').click()
  await peer.waitForFunction(()=>document.querySelector('#desk .nativeCfg .cfgSettings input')?.value==='12')
  await peer.close()
}
async function reconnectMobile(page){
  await page.bringToFront()
  await page.setViewportSize({width:360,height:760})
  const editor=page.locator('#lanDraft')
  const failed=page.waitForEvent('requestfailed',r=>r.url().endsWith('/api/status'))
  await page.route('**/api/status',route=>route.abort(),{times:1})
  await failed
  await page.waitForResponse(r=>r.url().endsWith('/api/status')&&r.ok(),{timeout:15000})
  assert.equal(await editor.inputValue(),'second edit')
  await editor.tap()
  await editor.fill('second edit mobile')
  await page.setViewportSize({width:760,height:360})
  await page.waitForFunction(()=>document.documentElement.scrollWidth<=innerWidth)
  assert.equal(await editor.inputValue(),'second edit mobile')
}
async function integrated(){
  const {url,password}=JSON.parse(require('node:fs').readFileSync(0,'utf8'))
  assert.match(url,/^https:\/\/127\.0\.0\.1:\d+$/)
  const browser=await chromium.launch({channel:'msedge',headless:true,args:['--disable-background-networking']})
  try{
    const errors=[],unexpected=[]
    async function open(username,remember){
      const context=await browser.newContext({ignoreHTTPSErrors:true,hasTouch:username==='two',viewport:{width:1440,height:960}})
      await context.route('**/*',route=>new URL(route.request().url()).origin===url?route.continue():route.abort())
      const page=await context.newPage()
      page.on('pageerror',error=>errors.push(error.message))
      page.on('response',r=>{
        if(r.request().method()==='GET'&&r.status()===429)errors.push('Asset throttled '+new URL(r.url()).pathname)
      })
      page.on('request',request=>{
        if(request.url().endsWith('/api/action')||/private draft|local import|second edit/.test(request.postData()||''))unexpected.push(request.url())
        if(request.url().endsWith('/api/workspace')){
          const {family,op}=request.postDataJSON()
          if(['launcher','integration','mods'].includes(family)&&!['inspect','list','providers','embeds','replies'].includes(op))
            unexpected.push(family+' '+op)
        }
      })
      page.setDefaultTimeout(7000)
      await page.goto(username==='delegate'?url:url+'/ecc')
      await page.fill('#username',username)
      await page.fill('#secret',password)
      if(remember)await page.check('#remember')
      await page.click('#connect')
      if(username==='delegate')await page.click('#openEcc')
      await page.waitForSelector(username==='media'?'#noAccess':'#fleet tr')
      const cookies=await context.cookies()
      assert.equal(cookies.length,1)
      assert(cookies[0].httpOnly&&cookies[0].secure&&cookies[0].sameSite==='Strict'&&(cookies[0].expires>0)===remember)
      assert.equal(await page.evaluate(()=>document.cookie),'')
      return page
    }
    const [first,second]=await Promise.all([open('one',true),open('two',false)])
    await Promise.all([overview(first),overview(second)])
    for(const tab of [first,second])await tab.locator('#channels button').filter({hasText:/^All$/}).click()
    await first.locator('#feed').getByText('mc-start',{exact:false}).first().waitFor()
    await second.locator('#feed').getByText('pz-stop',{exact:false}).first().waitFor()
    assert.match(await first.locator('#feed').textContent(),/mc-start/)
    assert.doesNotMatch(await first.locator('#feed').textContent(),/pz-stop/)
    assert.match(await second.locator('#feed').textContent(),/pz-stop/)
    await game(second,'PZ')
    assert(await second.isDisabled('#start'))
    await nav(second,'Dashboard').click()
    await nav(first,'Performance').click()
    await first.waitForSelector('#fleetPerformance .pf-curves')
    await nav(first,'Profiles').click()
    const library=first.locator('#profilesLibrary')
    await library.waitFor()
    assert.equal(await nav(first,'Profiles').getAttribute('aria-current'),'page')
    const state=library.locator('#libraryFilter')
    await state.selectOption('Offline')
    await library.getByText('No matching profiles.').waitFor()
    await state.selectOption('Running')
    await library.locator('#librarySort').selectOption('prefix')
    await library.locator('input[type=search]').fill('mc')
    await library.locator('.pl-row:visible').waitFor()
    assert.equal(await library.locator('.pl-row:visible').count(),1)
    assert.doesNotMatch(await library.innerText(),/PZ|CANARY/)
    if(process.env.ECC_PHASE8_PREVIEW==='1')await first.screenshot({path:path.join(__dirname,'Host/obj/phase8-lan.png')})
    await nav(first,'Dashboard').click()
    assert.equal(await library.isVisible(),false)
    assert.equal(await second.locator('#profilesLibrary').isVisible(),false)
    await nav(first,'Operations').click()
    await first.waitForSelector('#operations .eo-row')
    assert.match(await first.innerText('#operations .eo-row'),/MC[\s\S]*Restart/)
    assert.doesNotMatch(await first.innerText('#operations'),/PZ|CANARY/)
    await workspace(first,second)
    await session(first,'#personal')
    await first.selectOption('#theme','light')
    await first.check('#compact')
    await first.click('#preferences button')
    await first.waitForSelector('body.lanLight.compact')
    await first.reload()
    await first.waitForSelector('body.lanLight.compact')
    const admin=await open('delegate',false)
    await session(admin,'#manage')
    await admin.waitForSelector('#users .lu-account')
    assert.match(await admin.innerText('#users'),/\bone\b/)
    assert.doesNotMatch(await admin.innerText('#users'),/\btwo\b/)
    const viewer=await open('media',false)
    assert.equal(await viewer.locator('article').count(),0)
    assert.equal(await viewer.isVisible('#manage'),false)
    assert.equal(await viewer.isVisible('#desk'),false)
    const owner=await open('local',false)
    await session(owner,'#personal')
    const colors=new Set()
    for(const theme of ['ECC Original','Neon Black','Inferno','Discord','TeamSpeak','Mumble','Codex Dark']){
      await owner.selectOption('#theme',theme)
      assert.equal(await owner.getAttribute('html','data-palette'),theme)
      colors.add(await owner.evaluate(()=>getComputedStyle(document.documentElement).getPropertyValue('--palette-base')))
    }
    assert(colors.size>=5,'distinct account palettes')
    await owner.click('#motionPreview')
    assert.equal(await owner.evaluate(()=>window.eccNavigation.enabled),true)
    await owner.click('#preferences button')
    await owner.waitForSelector('#personalMessage:has-text("Changes saved")')
    await owner.reload()
    await owner.waitForSelector('html[data-palette="Codex Dark"]')
    assert.equal(await owner.evaluate(()=>window.eccNavigation.enabled),false)
    const report=owner.waitForResponse(r=>r.url().endsWith('/api/timing'),{timeout:14000})
    report.catch(()=>{}) // Preserve any earlier failed UI assertion when the fixture closes.
    await session(owner,'#personal')
    await owner.click('#motionPreview')
    await owner.click('#closeAccount')
    assert.equal(await second.getAttribute('html','data-palette'),'ECC Original')
    assert.equal(await second.evaluate(()=>window.eccNavigation.enabled),false)
    await nav(owner,'Profiles').click()
    await owner.waitForSelector('#profilesLibrary .pl-row')
    await nav(owner,'Performance').click()
    const board=owner.locator('#fleetPerformance')
    await board.getByText(/Fixture CPU/).first().waitFor()
    await board.getByText(/1250 MHz/).first().waitFor()
    assert.equal(await board.locator('.pf-curves .pf-card').count(),5)
    assert.match(await board.locator('.pf-gpu .pf-vram').textContent(),/VRAM/)
    assert.equal(await owner.isVisible('#metrics .metric:first-child'),false)
    assert.match(await owner.innerText('#metrics .metric:last-child'),/Bot online\s+AI local/)
    assert.equal(await second.isVisible('#metrics .metric:last-child'),false)
    const readings=await board.innerText()
    for(const label of ['5600 MT/s','2100 MHz','1250 MHz','NVMe SSD','Players 5'])assert(readings.includes(label),label)
    await board.locator('.pf-drive select').selectOption('D:')
    await board.getByText(/SATA HDD/).first().waitFor()
    const sent=await report
    assert.equal(sent.status(),204)
    const timing=sent.request().postDataJSON()
    assert.equal(timing.counts.length,12)
    assert(timing.counts.every(Number.isInteger)&&timing.counts[1]>0&&timing.counts[4]>0&&timing.counts[7]>0,JSON.stringify(timing))
    assert(Object.values(timing).every(v=>Number.isFinite(v)||v===timing.counts))
    console.log('Loopback Performance callbacks',JSON.stringify(timing))
    for(const [width,height] of [[1366,768],[1920,1080],[2560,1440]]){
      await owner.setViewportSize({width,height})
      await owner.evaluate(()=>new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done()))))
      const fit=await board.evaluate(node=>[node,node.querySelector('.pf-content'),document.documentElement].map(el=>
        [el.scrollWidth-el.clientWidth,el.scrollHeight-el.clientHeight]))
      assert(fit.flat().every(v=>v<=2),JSON.stringify({width,height,fit}))
    }
    await nav(owner,'Dashboard').click()
    assert.equal(await owner.isVisible('#metrics'),true)
    await owner.setViewportSize({width:1440,height:960})
    assert.equal(await owner.locator('#channels button').filter({hasText:/Project Zomboid|^PZ$/}).count(),0)
    await owner.locator('#channels button').filter({hasText:/Minecraft|^MC$/}).click()
    await owner.fill('#message','Fixture message')
    const messageSent=owner.waitForResponse(r=>r.url().endsWith('/api/workspace')&&r.request().postDataJSON().op==='chat')
    await owner.click('#send')
    assert((await messageSent).ok())
    await owner.waitForFunction(()=>document.querySelector('#delivery').textContent.startsWith('Sent'))
    await owner.locator('#channels button').filter({hasText:/^All$/}).click()
    await nav(owner,'Operations').click()
    const operations=owner.locator('#operations')
    await operations.getByRole('button',{name:'Manage Schedules'}).click()
    await operations.getByRole('button',{name:'Schedule Operation'}).click()
    const editor=operations.locator('.eo-editor')
    await editor.getByRole('button',{name:'Review'}).click()
    await editor.getByRole('button',{name:'Back'}).click()
    await editor.getByRole('button',{name:'Cancel'}).click()
    await nav(owner,'Dashboard').click()
    for(const [app,check] of [['discord','fixture-channel'],['agents','fixture-model'],
      ['embeds','Send embed'],['replies','fixture-trigger'],['providers','Save connection']]){
      const [name,id,choice]={
        discord:['Discord','discord'],agents:['AI Agents','agents'],
        embeds:['Discord','discord','Send embed'],replies:['Discord','discord','Manage Replies'],providers:['AI Agents','agents','Connection']
      }[app]
      await nav(owner,name).click()
      const win=owner.locator('#'+id)
      if(choice)await win.getByRole('button',{name:choice,exact:true}).first().click()
      await owner.waitForFunction(([id,label])=>document.getElementById(id)?.textContent.includes(label),[id,check])
      if(app==='discord'){
        await win.locator('.edc-overview').waitFor()
        await win.locator('.edc-connection').click()
        await owner.click('#toolCancel')
        await win.getByText('Open live logs',{exact:true}).click()
        assert.equal(await owner.inputValue('#discordChannel'),'123456789012345678')
        await owner.click('#discordHistory')
        await owner.waitForSelector('[data-discord-id]:has-text("Fixture incoming")')
        assert.doesNotMatch(await owner.locator('[data-discord-id]').first().innerText(),/Invalid Date|NaN/)
        await owner.click('#discordHistory')
        await owner.fill('#message','Fixture Discord message')
        await owner.click('#send')
        await owner.waitForSelector('#delivery:has-text("Sent · Discord")')
        await owner.click('#discordEmbed')
        await owner.locator('.edc-dialog [name=title]').waitFor()
        await owner.locator('.edc-dialog').getByRole('button',{name:'Cancel',exact:true}).click()
        await owner.locator('.edc-dialog').waitFor({state:'detached'})
      }
      if(app==='agents'){
        await win.locator('.ea-chat textarea').fill('Fixture AI prompt')
        await win.locator('.ea-chat button').click()
        await win.locator('.ea-bubble.reply:has-text("Fixture AI response")').waitFor()
      }
      if(app==='embeds'){
        await win.locator('[name=title]').fill('Fixture announcement')
        await win.getByRole('button',{name:'Clean preview',exact:true}).click()
        assert.match(await win.locator('.ee-message').innerText(),/Fixture announcement/)
        await win.locator('.edc-embed-editor').getByRole('button',{name:'Send embed',exact:true}).click()
        await owner.waitForSelector('#toolImpact:has-text("fixture-channel")')
        await owner.click('#toolCancel')
        assert.equal(await win.locator('[name=title]').inputValue(),'Fixture announcement')
      }
      if(app==='replies'){
        await win.getByText('Delete reply',{exact:true}).click()
        await owner.click('#toolCancel')
        await win.getByText('Edit reply',{exact:true}).click()
        assert.equal(await win.locator('[name=response]').inputValue(),'Fixture response')
        await win.locator('[name=response]').fill('Draft only')
        await win.getByText('Save reply',{exact:true}).click()
        await owner.click('#toolCancel')
        assert.equal(await win.locator('[name=response]').inputValue(),'Draft only')
      }
      if(app==='providers'){
        const key=win.locator('input[type=password][name=key]')
        assert.equal(await key.inputValue(),'')
        assert.equal(await win.locator('[name=model]').inputValue(),'fixture-model')
        await win.locator('[name=endpoint]').fill('http://127.0.0.1:11435')
        await win.getByText('Save connection',{exact:true}).click()
        await win.getByText('Changing the API server requires',{exact:false}).waitFor()
        await key.fill('private draft')
        await win.getByText('Save connection',{exact:true}).click()
        await owner.waitForSelector('#toolReview[open]')
        assert.doesNotMatch(await owner.innerText('#toolImpact'),/private draft/)
        await owner.click('#toolCancel')
      }
      if(app==='embeds'||app==='replies'){
        await win.locator('.edc-tabs button').first().click()
        await owner.waitForSelector('#toolReview[open]')
        assert.match(await owner.innerText('#toolImpact'),/Discard this unsaved Discord draft/)
        await owner.click('#toolConfirm')
        await win.locator('.edc-overview').waitFor()
      }
      await nav(owner,'Dashboard').click()
    }
    if(process.env.ECC_CAPTURE_PARITY==='1'){
      await session(owner,'#personal')
      await owner.selectOption('#theme','ECC Original')
      await owner.click('#preferences button')
      await owner.waitForSelector('#personalMessage:has-text("Changes saved")')
      await owner.reload()
      await overview(owner)
      await owner.waitForSelector('html[data-palette="ECC Original"]')
    }
    await game(owner,'MC')
    await capture(owner,'Desktop')
    for(const [app,check] of [['profile','Automation'],['players','Offline'],['tools','Check PID'],['items','Example'],['chat','Review chat'],['commands','Example'],
      ['launcher','Launcher · Original'],['mods','Read-only inventory']]){
      const name={profile:'Profile Editor',players:'Players',tools:'Server Manager',items:'Item Spawner',chat:'Server Commands',commands:'Server Commands',launcher:'Server Manager',mods:'Minecraft Mods'}[app]
      const win=await tool(owner,name)
      if(['items','commands','chat','players','mods'].includes(app))await win.locator('.gt.gt-native').first().waitFor()
      if(app==='chat')await win.locator('.gt-tabs').getByRole('button',{name:'Chat',exact:true}).click()
      if(app==='mods'){await win.locator('.mv-catalog').waitFor();await capture(owner,'Mods')}
      if(app==='launcher')await win.getByRole('button',{name:'Launcher',exact:true}).click()
      if(app==='tools')await win.getByRole('button',{name:'Verify',exact:true}).click()
      if(app==='profile'){
        await win.locator('.eccEditor [data-action="page:Automation"]').click()
        assert(await win.locator('[data-key=auto]').isChecked())
      }
      await win.getByText(new RegExp(check,'i')).first().waitFor()
      if(['launcher','commands','profile','items'].includes(app))await capture(owner,app)
      if(app==='launcher'){
        await win.locator('[data-action="launcher:apply"]').click()
        await owner.click('#toolCancel')
        const priority=win.locator('.eccEditor [data-key=priority]')
        await priority.selectOption('Above normal')
        assert(await win.locator('[data-action="launcher:apply"]').isDisabled())
        await win.locator('.edfoot [data-action=save]').click()
        await owner.waitForSelector('#toolImpact:has-text("Above normal")')
        await owner.click('#toolCancel')
        assert.equal(await priority.inputValue(),'Above normal')
      }
      if(app==='mods'){
        assert.equal(await win.locator('[data-mod-action]').count(),1)
        // Complete a refresh while its retained window is detached. Returning
        // to this profile must allow a fresh, authorized request.
        const body=await win.locator('.gt.gt-native').first().elementHandle()
        let release
        const gate=new Promise(resolve=>{release=resolve})
        const isMods=request=>request.url().endsWith('/api/workspace')&&request.postDataJSON().family==='mods'
        const hold=async route=>{
          if(isMods(route.request()))await gate
          await route.fallback()
        }
        await owner.route('**/api/workspace',hold)
        try{
          await Promise.all([owner.waitForRequest(isMods),win.locator('[data-mod-action=list]').click()])
          assert(await body.evaluate(el=>el.inert))
          await game(owner,'PZ')
          assert(!await body.evaluate(el=>el.isConnected))
          release()
          await owner.waitForFunction(el=>!el.inert,body)
          await game(owner,'MC')
          assert(await body.evaluate(el=>el.isConnected&&!el.inert))
        }finally{
          release()
          await owner.unroute('**/api/workspace',hold)
        }
        const refreshed=owner.waitForResponse(r=>isMods(r.request()))
        await win.locator('[data-mod-action=list]').click()
        assert((await refreshed).ok())
      }
      await win.locator('[data-tip=Close]').click()
    }
    const java=await tool(owner,'Java & Memory')
    const initial=java.getByLabel('Initial RAM (GiB)',{exact:true})
    assert.equal(await initial.inputValue(),'2')
    assert.equal(await java.getByLabel('Maximum RAM (GiB)',{exact:true}).inputValue(),'8')
    await initial.fill('3')
    await java.getByRole('button',{name:'Review in Server Manager'}).click()
    const manager=owner.locator('#desk .window[data-name="Server Manager"]')
    assert.equal(await manager.locator('[data-key=minRam]').inputValue(),'3')
    assert.equal(await manager.locator('[data-key=ram]').inputValue(),'8')
    await manager.locator('.edfoot [data-action=save]').click()
    await owner.waitForSelector('#toolImpact:has-text("minRam")')
    await owner.click('#toolCancel')
    await manager.locator('[data-tip=Close]').click()
    await java.locator('[data-tip=Close]').click()
    await nav(owner,'Dashboard').click()
    await owner.setViewportSize({width:390,height:844})
    for(const prefix of ['PZ','HY']){
      await game(owner,prefix)
      const control=owner.locator('#desk .window[data-name="Server Control"]')
      if(await control.isVisible())await control.locator('[data-tip=Minimize]').click()
      await tool(owner,'Server Manager')
      const win=owner.locator('#desk .window[data-name="Server Manager"]')
      await win.getByRole('button',{name:'Verify',exact:true}).click()
      if(prefix==='PZ'){
        await win.getByText('Stop when empty',{exact:true}).click()
        await owner.waitForSelector('#toolImpact:has-text("Review fixture PZ")')
        await owner.click('#toolConfirm')
        await win.getByText('Pending fixture PZ',{exact:true}).waitFor()
        await win.getByText('Cancel pending request').click()
        await win.getByText('Cancelled fixture PZ').waitFor()
      }else{
        await win.getByText('Stop Hytale and run the official downloader on the server PC. Verify files in Hytale Manager before starting.',{exact:true}).waitFor()
        assert.equal(await win.getByRole('button',{name:/Update Hytale offline|Check request result|Cancel pending request/}).count(),0)
      }
      await win.locator('[data-tip=Close]').click()
      await nav(owner,'Dashboard').click()
    }
    await owner.setViewportSize({width:1440,height:960})
    await ownerConflict(owner,errors,true)
    await first.bringToFront()
    await game(first,'MC')
    if(await first.locator('#shortcuts [data-shortcut="Config Editor"]:enabled').count()){
      const restricted=await tool(first,'Config Editor')
      await restricted.getByText(/Unavailable for this account/).waitFor()
    }
    assert.equal(await first.locator('#desk .nativeCfg').count(),0)
    await session(first,'#disconnect')
    await first.waitForSelector('#login')
    assert.equal(await first.locator('#desk .window').count(),0)
    assert.equal(await second.inputValue('#lanDraft'),'second edit')
    await reconnectMobile(second)
    await second.setViewportSize({width:360,height:760})
    await second.reload()
    await overview(second)
    await second.locator('#channels button').filter({hasText:/^All$/}).click()
    await second.locator('#feed').getByText('pz-stop',{exact:false}).first().waitFor()
    assert.match(await second.textContent('#feed'),/pz-stop/)
    assert.equal(await second.locator('#dashboard').isVisible(),true)
    assert.deepEqual(unexpected,[])
    assert.deepEqual(errors,[])
    console.log('PASS two isolated Edge users with real loopback HTTPS, cookies, filters, reload and logout')
  }finally{await browser.close()}
}
async function native(){
  const {url,password,charts}=JSON.parse(require('node:fs').readFileSync(0,'utf8'))
  assert.match(url,/^https:\/\/127\.0\.0\.1:\d+$/)
  const browser=await chromium.launch({channel:'msedge',headless:true,args:['--disable-background-networking']})
  try{
    const errors=[]
    const context=await browser.newContext({ignoreHTTPSErrors:true})
    await context.route('**/*',route=>new URL(route.request().url()).origin===url?route.continue():route.abort())
    const page=await context.newPage()
    page.on('pageerror',e=>errors.push(e.message))
    await page.goto(url+'/ecc')
    await page.fill('#username','fixtureowner')
    await page.fill('#secret',password)
    await page.click('#connect')
    await page.waitForSelector('#fleet tr')
    if(charts){
      const peer=await context.newPage()
      peer.on('pageerror',e=>errors.push(e.message))
      await peer.goto(url+'/ecc')
      await Promise.all([page,peer].map(async (tab,index)=>{
        const response=tab.waitForResponse(r=>r.url().endsWith('/api/timing'),{timeout:15000})
        await nav(tab,'Performance').click()
        await tab.getByText(/Fixture CPU/).first().waitFor()
        const result=await response
        assert.equal(result.status(),204)
        const {frames,elapsed,missed,peak,inputP95,counts}=result.request().postDataJSON()
        assert(counts[3]>1&&counts[2]===0)
        console.log('Concurrent board',JSON.stringify({index,frames,elapsed,missed,peak,inputP95}))
      }))
      // Keep the simultaneous results, including incomplete or throttled
      // samples. Then measure each foreground page under the same host load.
      async function navigation(tab,index,mode){
        const library=await tab.evaluate(()=>new Promise(resolve=>{
          const frames=[]
          let hidden=0,focused=0
          function step(t){
            frames.push(t)
            if(document.hidden)hidden++
            if(document.hasFocus())focused++
            if(frames.length===3)document.querySelector('main>nav [data-tip=Profiles]').click()
            if(frames.length===35)document.querySelector('#profilesLibrary input[type=search]')?.focus()
            if(frames.length===70)document.querySelector('main>nav [data-tip=Dashboard]').click()
            if(frames.length===100)document.querySelector('main>nav [data-tip=Profiles]').click()
            if(frames.length<140&&t-frames[0]<5000){requestAnimationFrame(step);return}
            const delays=frames.slice(1).map((time,i)=>time-frames[i]).sort((a,b)=>a-b)
            resolve({intervals:delays.length,complete:frames.length===140,hidden,focused,peak:delays.at(-1),p95:delays[Math.floor(.95*delays.length)],missed:delays.filter(x=>x>16.67).length})
          }
          requestAnimationFrame(step)
        }))
        console.log('Profile navigation',JSON.stringify({index,mode,...library}))
        if(library.complete)await tab.waitForSelector('#profilesLibrary .pl-row')
      }
      await Promise.all([page,peer].map((tab,index)=>navigation(tab,index,'simultaneous')))
      for(const [index,tab] of [page,peer].entries()){
        await tab.bringToFront()
        await nav(tab,'Dashboard').click()
        await navigation(tab,index,'foreground')
      }
      await peer.close()
      await nav(page,'Dashboard').click()
    }
    await ownerConflict(page,errors)
    assert.deepEqual(errors,[])
  }finally{await browser.close()}
}
;(process.argv.includes('--native')?native():process.argv.includes('--https')?integrated():test()).catch(error=>{console.error(error);process.exitCode=1})
