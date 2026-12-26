const assert=require('node:assert/strict')
const path=require('node:path')
const {chromium}=require('playwright')
async function overview(page){
  await page.click('#overview')
  await page.waitForSelector('#servers article')
}
async function test(){
  const browser=await chromium.launch({channel:'msedge',headless:true})
  try{
    const context=await browser.newContext({viewport:{width:360,height:760}})
    const page=await context.newPage()
    const errors=[],calls=[]
    page.on('pageerror',e=>errors.push(e.message))
    let failLogout=true,signed=false,control=false,revoke=false
    await page.context().route('**/*',async route=>{
      const req=route.request(),url=new URL(req.url()),name=url.pathname.slice(1)
      if(url.origin!=='https://ecc.test')return route.abort()
      if(name==='ecc')return route.fulfill({path:path.join(__dirname,'Web','remote.html')})
      if(/^(remote|lan-users|performance|reply-library|embed-editor)\.(html|css|js)$/.test(name)||['personalize.css','icons.js','art.js','images.js','landscape.svg'].includes(name))return route.fulfill({path:path.join(__dirname,'Web',name)})
      if(name==='patch.png')return route.fulfill({status:204})
      assert.equal(req.method(),'POST')
      assert.equal(req.headers().authorization,undefined)
      calls.push([name,req.postDataJSON()])
      if(name==='api/login'){signed=true;return route.fulfill({json:{ok:true}})}
      if(name==='api/logout'&&failLogout){failLogout=false;return route.abort()}
      if(name==='api/logout'){signed=false;return route.fulfill({status:204})}
      if(name==='api/action')return route.abort()
      assert.equal(name,'api/status')
      if(!signed||revoke)return route.fulfill({status:401})
      return route.fulfill({json:{ok:true,username:'tester',role:'Operator',metrics:null,logs:[{text:'private log'}],
        servers:[{name:'Private server',prefix:'MC',revision:'r1',canControl:control,canStart:true}]}})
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
    assert.equal(await page.isVisible('.start'),false)
    assert.equal(await page.textContent('#cpu'),'—')
    assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true)
    control=true
    await page.reload()
    await overview(page)
    await page.click('.start')
    await page.click('#apply')
    await page.getByText(/Outcome unknown/).waitFor()
    await page.waitForFunction(()=>!document.querySelector('.start').disabled)
    assert.equal(calls.filter(([op])=>op==='api/action').length,1)
    await page.click('.start')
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
    await page.click('#leave')
    await page.waitForSelector('#login')
    await page.getByText(/Sign-out unconfirmed/).waitFor()
    assert.equal(calls.filter(([op])=>op==='api/logout').length,1)
    await page.click('#leave')
    await page.waitForSelector('#login')
    assert.deepEqual(calls.at(-1),['api/logout',{}])
    await other.getByText(/account changed in another tab/).waitFor()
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
async function workspace(first,second){
  const active='.desk:not([hidden])'
  const draft=active+' .appWindow[data-app=draft]'
  const editor=draft+' textarea'
  const server=active+' .appIcon[data-app=server]'
  const shortcut=active+' .appIcon[data-app=draft]'
  await second.locator(shortcut).tap()
  await second.fill(editor,'second private draft')
  await first.bringToFront()
  await first.click('#fullscreen')
  await first.waitForFunction(()=>!!document.fullscreenElement)
  await first.click('#fullscreen')
  await first.waitForFunction(()=>!document.fullscreenElement)
  assert.equal(await first.getAttribute(server,'data-prefix'),'MC')
  assert.equal(await second.getAttribute(server,'data-prefix'),'PZ')
  const icon=first.locator(server)
  const initial=await icon.boundingBox()
  await drag(first,icon,135,20)
  const savedX=await icon.evaluate(node=>node.offsetLeft)
  assert((await icon.boundingBox()).x>initial.x)
  await icon.press('Enter')
  await first.waitForSelector(active+'[data-prefix=MC]')
  assert.equal(await second.getAttribute(active,'data-prefix'),'')
  await first.click(shortcut)
  await Promise.all([first.fill(editor,'first private draft'),second.fill(editor,'second edit')])
  await first.setInputFiles(draft+' input[type=file]',{name:'local.txt',mimeType:'text/plain',buffer:Buffer.from('local import')})
  await first.waitForFunction(selector=>document.querySelector(selector).value.includes('local import'),editor)
  const content=await first.inputValue(editor)
  assert.match(content,/first private draft/)
  const win=first.locator(draft),bar=win.locator('.windowBar')
  const before=await win.boundingBox()
  await first.evaluate(()=>{
    window.framesDuringDrag=[]
    window.sample=requestAnimationFrame(function tick(t){
      window.framesDuringDrag.push(t)
      if(window.framesDuringDrag.length<300)window.sample=requestAnimationFrame(tick)
    })
  })
  await drag(first,bar,64,36)
  const moved=await win.boundingBox()
  assert(moved.x>before.x&&moved.y>before.y)
  await drag(first,win.locator('.resizeHandle[data-edge=se]'),60,40)
  const resized=await win.boundingBox()
  assert(resized.width>moved.width&&resized.height>moved.height)
  await drag(first,win.locator('.resizeHandle[data-edge=w]'),-20,0)
  const widened=await win.boundingBox()
  assert(widened.x<resized.x&&widened.width>resized.width)
  const frames=await first.evaluate(()=>{cancelAnimationFrame(window.sample);return window.framesDuringDrag})
  const intervals=frames.slice(1).map((t,i)=>t-frames[i]).sort((a,b)=>a-b)
  assert(intervals.length>1)
  console.log('Loopback headless Edge drag/resize rAF intervals',intervals.length,'p95 ms',intervals[Math.ceil(intervals.length*.95)-1].toFixed(2))
  await bar.press('ArrowLeft')
  assert((await win.boundingBox()).x<widened.x)
  const area=await first.locator(active).boundingBox()
  const handle=await bar.boundingBox()
  await drag(first,bar,area.x+4-handle.x-handle.width/2,area.y+4-handle.y-handle.height/2)
  const snapped=await win.boundingBox()
  assert(Math.abs(snapped.x-area.x)<2&&Math.abs(snapped.y-area.y)<2)
  assert(Math.abs(snapped.width-area.width/2)<2&&Math.abs(snapped.height-area.height/2)<2)
  await first.evaluate(()=>document.documentElement.style.zoom='125%')
  await first.waitForFunction(s=>document.querySelector(s).offsetLeft===0,draft)
  const width=await win.evaluate(node=>node.offsetWidth)
  await bar.press('Shift+ArrowLeft')
  assert.equal(await win.evaluate(node=>node.offsetWidth),width-12)
  await bar.press('ArrowRight')
  assert.equal(await win.evaluate(node=>node.offsetLeft),12)
  await first.evaluate(()=>document.documentElement.style.zoom='')
  await first.click('#home')
  await first.click(shortcut)
  assert.equal(await first.inputValue(editor),'')
  await first.locator(draft+' .closeWindow').click()
  await first.click(server)
  assert.equal(await first.inputValue(editor),content)
  assert.equal(await second.inputValue(editor),'second edit')
  await first.reload()
  await first.waitForSelector(server)
  assert.equal(await icon.evaluate(node=>node.offsetLeft),savedX)
  await first.click(server)
  await first.click(shortcut)
  assert.equal(await first.inputValue(editor),'')
  assert.equal(await second.inputValue(editor),'second edit')
}
async function ownerConflict(owner,errors){
  const peer=await owner.context().newPage()
  peer.setDefaultTimeout(7000)
  peer.on('pageerror',error=>errors.push(error.message))
  await peer.goto(owner.url())
  for(const page of [owner,peer]){
    await page.bringToFront()
    await page.click('.appIcon[data-prefix="MC"]')
    await page.click('.desk:not([hidden]) .appIcon[data-app=config]')
    await page.fill('.configFields input',page===owner?'12':'13')
    assert.doesNotMatch(await page.innerText('body'),/CANARY/)
  }
  await owner.bringToFront()
  await owner.getByRole('button',{name:'Edit as text'}).click()
  const source=owner.locator('.configFields textarea')
  assert.equal(await source.inputValue(),'max-players=12')
  await source.fill('rcon.password=CANARY')
  await owner.click('.configFields button')
  await owner.waitForSelector('.windowBody p:has-text("original order")')
  await source.fill('max-players=12')
  await owner.click('.configFields button')
  await owner.waitForSelector('.windowBody p:has-text("max-players saved")')
  await peer.bringToFront()
  const conflict=peer.waitForResponse(r=>r.url().endsWith('/api/config')&&r.request().postDataJSON().op==='save')
  await peer.click('.configFields button')
  assert.equal((await conflict).status(),409)
  await peer.waitForSelector('.windowBody p:has-text("reload")')
  assert.equal(await peer.inputValue('.configFields input'),'13')
  await peer.getByRole('button',{name:'Reload',exact:true}).click()
  await peer.waitForFunction(()=>document.querySelector('.configFields input')?.value==='12')
  await peer.close()
}
async function reconnectMobile(page){
  await page.bringToFront()
  await page.setViewportSize({width:360,height:760})
  const editor=page.locator('.desk:not([hidden]) textarea')
  await page.route('**/api/status',route=>route.abort(),{times:1})
  await editor.waitFor({state:'hidden'})
  assert.doesNotMatch(await page.innerText('body'),/second edit/)
  await editor.waitFor({state:'visible',timeout:15000})
  assert.equal(await editor.inputValue(),'second edit')
  await editor.tap()
  await editor.fill('second edit mobile')
  await page.setViewportSize({width:760,height:360})
  await page.waitForFunction(()=>{
    const win=document.querySelector('.desk:not([hidden]) .appWindow')
    return win.offsetLeft+win.offsetWidth<=win.parentNode.clientWidth&&
      win.offsetTop+win.offsetHeight<=win.parentNode.clientHeight&&document.documentElement.scrollWidth<=innerWidth
  })
  assert.equal(await editor.inputValue(),'second edit mobile')
  await page.locator('.desk:not([hidden]) .closeWindow').tap()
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
      await page.waitForSelector(username==='media'?'#noAccess':'#desktop')
      const cookies=await context.cookies()
      assert.equal(cookies.length,1)
      assert(cookies[0].httpOnly&&cookies[0].secure&&cookies[0].sameSite==='Strict'&&(cookies[0].expires>0)===remember)
      assert.equal(await page.evaluate(()=>document.cookie),'')
      return page
    }
    const [first,second]=await Promise.all([open('one',true),open('two',false)])
    await Promise.all([overview(first),overview(second)])
    assert.match(await first.locator('#feed').innerText(),/mc-start/)
    assert.doesNotMatch(await first.locator('#feed').innerText(),/pz-stop/)
    assert.match(await second.locator('#feed').innerText(),/pz-stop/)
    assert.equal(await second.locator('.start').isVisible(),false)
    await Promise.all([first.click('#overview'),second.click('#overview')])
    for(const app of ['performance','library','operations']){
      await first.click('#workspaceBar [data-view='+app+']')
      const win=first.locator('.appWindow[data-app='+app+']')
      if(app==='library'){
        assert(await win.evaluate(w=>w.clientWidth>=w.parentNode.clientWidth-6&&w.clientHeight>=w.parentNode.clientHeight-6))
        assert.equal(await win.locator('.maximize').isVisible(),false)
        assert.equal(await first.locator('#home').getAttribute('aria-pressed'),'false')
        assert.equal(await first.locator('#workspaceBar [data-view=library]').getAttribute('aria-pressed'),'true')
        const state=win.getByLabel('Filter by status')
        await state.selectOption('offline')
        await win.getByText('No matching profiles.').waitFor()
        await state.selectOption('online')
        await win.getByLabel('Sort profiles').selectOption('prefix')
        await win.getByLabel('Filter profiles').fill('mc')
        assert.equal(await win.locator('.viewEntry:visible').count(),1)
        if(process.env.ECC_PHASE8_PREVIEW==='1')await first.screenshot({path:path.join(__dirname,'Host/obj/phase8-lan.png')})
        await first.click('#home')
        assert.equal(await win.isVisible(),false)
        await first.click('#workspaceBar [data-view=library]')
        assert.equal(await win.getByLabel('Filter profiles').inputValue(),'mc')
        assert.equal(await second.locator('.appWindow[data-app=library]').count(),0)
      }
      if(app==='performance')await win.locator('.trend').first().waitFor()
      else{
        assert.match(await win.innerText(),app==='operations'?/MC · Restart/:/MC/)
        assert.doesNotMatch(await win.innerText(),/PZ|CANARY/)
      }
      await win.locator('.closeWindow').click()
    }
    await workspace(first,second)
    await first.click('#personal')
    await first.selectOption('#theme','light')
    await first.check('#compact')
    await first.click('#preferences button')
    await first.waitForSelector('body.light.compact')
    await first.reload()
    await first.waitForSelector('body.light.compact')
    const admin=await open('delegate',false)
    await admin.click('#manage')
    await admin.waitForSelector('#users .lu-account')
    assert.match(await admin.innerText('#users'),/\bone\b/)
    assert.doesNotMatch(await admin.innerText('#users'),/\btwo\b/)
    const viewer=await open('media',false)
    assert.equal(await viewer.locator('article').count(),0)
    assert.equal(await viewer.isVisible('#manage'),false)
    assert.equal(await viewer.isVisible('#desktop'),false)
    const owner=await open('local',false)
    await owner.click('#personal')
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
    await owner.click('#personal')
    await owner.click('#motionPreview')
    await owner.click('#closeAccount')
    assert.equal(await second.getAttribute('html','data-palette'),'ECC Original')
    assert.equal(await second.evaluate(()=>window.eccNavigation.enabled),false)
    await owner.click('#workspaceBar [data-view=performance]')
    const board=owner.locator('#fleetPerformance')
    await board.getByText(/Fixture CPU/).first().waitFor()
    await board.getByText(/1250 MHz/).first().waitFor()
    assert.equal(await board.locator('.pf-curves .pf-card').count(),6)
    assert.equal(await owner.isVisible('#metrics'),false)
    assert.equal(await owner.innerText('#integrations'),'Bot online · AI local')
    assert.equal(await second.isVisible('#integrations'),false)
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
    await owner.locator('.appWindow[data-app=performance] .closeWindow').click()
    assert.equal(await owner.isVisible('#metrics'),true)
    await owner.setViewportSize({width:1440,height:960})
    assert.equal(await owner.locator('#logSources [data-source=PZ]').count(),0)
    await owner.click('#logSources [data-source=MC]')
    await owner.fill('#liveText','Fixture message')
    await owner.click('#liveSend')
    await owner.waitForSelector('#delivery:has-text("Sent to server adapter")')
    await owner.click('#logSources [data-source=""]')
    for(const [app,check] of [['discord','fixture-channel'],['agents','Fixture LLM'],['schedules','New schedule'],
      ['embeds','Send embed'],['replies','fixture-trigger'],['providers','Save provider']]){
      await owner.click('#workspaceBar [data-view='+app+']')
      const win=owner.locator('.appWindow[data-app='+app+']')
      await owner.waitForFunction(([app,label])=>document.querySelector('.appWindow[data-app='+app+']')?.textContent.includes(label),[app,check])
      if(app==='discord'){
        await win.getByRole('button',{name:'Connect bot'}).click()
        await owner.click('#toolCancel')
      }
      if(app==='schedules'){
        await win.getByText('New schedule').click()
        await win.getByText('Save and enable').click()
        await owner.click('#toolCancel')
      }
      if(app==='embeds'){
        await win.locator('[name=title]').fill('Fixture announcement')
        await win.getByRole('button',{name:'Clean preview',exact:true}).click()
        assert.match(await win.locator('.ee-message').innerText(),/Fixture announcement/)
        await win.getByRole('button',{name:'Send embed',exact:true}).click()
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
        await win.getByText('Save provider',{exact:true}).click()
        await win.getByText('Changing the API server requires',{exact:false}).waitFor()
        await key.fill('private draft')
        await win.getByText('Save provider',{exact:true}).click()
        await owner.waitForSelector('#toolReview[open]')
        assert.doesNotMatch(await owner.innerText('#toolImpact'),/private draft/)
        await owner.click('#toolCancel')
      }
      await win.locator('.closeWindow').click()
      if(app==='embeds'||app==='replies'){
        await owner.waitForSelector('#toolReview[open]')
        assert.match(await owner.innerText('#toolImpact'),/Discard this unsaved Discord draft/)
        await owner.click('#toolConfirm')
        await win.waitFor({state:'detached'})
      }
    }
    await owner.click('.appIcon[data-prefix="MC"]')
    for(const [app,check] of [['profile','Automation'],['players','Offline'],['tools','Check PID'],['items','Example'],['chat','Review chat'],['commands','Example'],
      ['launcher','Profile and startup'],['mods','Read-only inventory']]){
      await owner.click('.desk:not([hidden]) .appIcon[data-app='+app+']')
      const win=owner.locator('.desk:not([hidden]) .appWindow[data-app='+app+']')
      await win.getByText(check,{exact:false}).first().waitFor()
      if(app==='launcher'){
        await win.locator('.launchApply').click()
        await owner.click('#toolCancel')
        const priority=win.locator('.launchSettings [name=priority]')
        await priority.selectOption('Above normal')
        assert(await win.locator('.launchApply').isDisabled())
        await win.getByText('Save profile settings',{exact:true}).click()
        await owner.waitForSelector('#toolImpact:has-text("Above normal")')
        await owner.click('#toolCancel')
        assert.equal(await priority.inputValue(),'Above normal')
      }
      if(app==='mods'){
        assert.equal(await win.locator('[data-mod-action]').count(),1)
        const refreshed=owner.waitForResponse(r=>r.url().endsWith('/api/workspace')&&r.request().postDataJSON().family==='mods')
        await win.locator('[data-mod-action=list]').click()
        assert((await refreshed).ok())
      }
      await win.locator('.closeWindow').click()
    }
    await owner.click('#home')
    await owner.setViewportSize({width:390,height:844})
    for(const [prefix,label] of [['PZ','Stop when empty'],['HY','Update Hytale offline']]){
      await owner.click('.appIcon[data-prefix="'+prefix+'"]')
      await owner.click('.desk:not([hidden]) .appIcon[data-app=tools]')
      const win=owner.locator('.desk:not([hidden]) .appWindow[data-app=tools]')
      await win.getByText(label,{exact:true}).click()
      await owner.waitForSelector('#toolImpact:has-text("Review fixture '+prefix+'")')
      await owner.click('#toolConfirm')
      await win.getByText('Pending fixture '+prefix,{exact:true}).waitFor()
      if(prefix==='PZ'){
        await win.getByText('Cancel pending request').click()
        await win.getByText('Cancelled fixture PZ').waitFor()
      }else{
        await win.getByRole('button',{name:'Check request result'}).click()
        await win.getByText('Confirmed fixture HY').waitFor()
      }
      await win.locator('.closeWindow').click()
      await owner.click('#home')
    }
    await owner.setViewportSize({width:1440,height:960})
    await ownerConflict(owner,errors)
    assert.equal(await first.locator('.appIcon[data-app=config]').count(),0)
    await first.click('#disconnect')
    await first.waitForSelector('#login')
    assert.equal(await first.locator('.appWindow').count(),0)
    assert.equal(await second.inputValue('.desk:not([hidden]) textarea'),'second edit')
    await reconnectMobile(second)
    await second.setViewportSize({width:360,height:760})
    await second.reload()
    await overview(second)
    assert.match(await second.innerText('#feed'),/pz-stop/)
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
    await page.waitForSelector('#desktop')
    if(charts){
      const peer=await context.newPage()
      peer.on('pageerror',e=>errors.push(e.message))
      await peer.goto(url+'/ecc')
      await Promise.all([page,peer].map(async (tab,index)=>{
        const response=tab.waitForResponse(r=>r.url().endsWith('/api/timing'),{timeout:15000})
        await tab.click('#workspaceBar [data-view=performance]')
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
            if(frames.length===3)document.querySelector('#workspaceBar [data-view=library]').click()
            if(frames.length===35)document.querySelector('[data-app=library] .viewHeading input')?.focus()
            if(frames.length===70)document.querySelector('#home').click()
            if(frames.length===100)document.querySelector('#workspaceBar [data-view=library]').click()
            if(frames.length<140&&t-frames[0]<5000){requestAnimationFrame(step);return}
            const delays=frames.slice(1).map((time,i)=>time-frames[i]).sort((a,b)=>a-b)
            resolve({intervals:delays.length,complete:frames.length===140,hidden,focused,peak:delays.at(-1),p95:delays[Math.floor(.95*delays.length)],missed:delays.filter(x=>x>16.67).length})
          }
          requestAnimationFrame(step)
        }))
        console.log('Profile navigation',JSON.stringify({index,mode,...library}))
        if(library.complete)await tab.waitForSelector('.profileGrid .viewEntry')
      }
      await Promise.all([page,peer].map((tab,index)=>navigation(tab,index,'simultaneous')))
      for(const [index,tab] of [page,peer].entries()){
        await tab.bringToFront()
        await tab.click('#home')
        await navigation(tab,index,'foreground')
      }
      await peer.close()
      await page.click('#home')
    }
    await ownerConflict(page,errors)
    assert.deepEqual(errors,[])
  }finally{await browser.close()}
}
;(process.argv.includes('--native')?native():process.argv.includes('--https')?integrated():test()).catch(error=>{console.error(error);process.exitCode=1})
