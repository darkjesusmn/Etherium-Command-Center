// Child of the disposable LAN harness. Standard output is exclusively the
// in-memory WebView transport. Credentials arrive over a private pipe only.
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm'),assert=require('node:assert/strict')
const {spawnSync}=require('node:child_process'),{createHash,webcrypto}=require('node:crypto')
const {chromium}=require('playwright')
const lines=require('node:readline').createInterface({input:process.stdin,crlfDelay:Infinity})
const read=file=>fs.readFileSync(path.join(__dirname,'Web',file+'.js'),'utf8')
function between(text,a,b){
  const start=text.indexOf(a),end=text.indexOf(b,start)
  assert(start>=0&&end>start)
  return text.slice(start,end)
}
let hostReceive,stage='setup'
function adapter(root,profiles){
  const hostProfiles=[],games={mc:'Minecraft',hy:'Hytale',spt:'SPT',pz:'ProjectZomboid'}
  const write=(file,data)=>{fs.mkdirSync(path.dirname(file),{recursive:true});fs.writeFileSync(file,data)}
  for(const [prefix,id] of Object.entries(profiles)){
    const game=path.join(root,'Games',prefix)
    const profile={Prefix:prefix,FolderPath:game,KnownGame:games[id],GameName:games[id],ProcessName:'fixture',ExePath:'fixture.exe'}
    if(id==='mc'||id==='hy')write(path.join(game,'mods',prefix+'.jar'),'inert fixture')
    if(id==='pz'){
      profile.ServerName='game'
      profile.ConfigRoot=path.join(game,'cache','Server')
      profile.LaunchArgs='-servername game -cachedir cache'
      profile.EccDesktop={config:'cache\\Server\\game.ini'}
      write(path.join(profile.ConfigRoot,'game.ini'),'Mods=Same\r\nWorkshopItems=\r\nPublicName=PRIVATE_CANARY\r\n')
      write(path.join(game,'cache','mods','Same','mod.info'),'id=Same\nname=Same\n')
    }
    if(id==='spt'){
      for(const file of ['SPT.Server.exe','EscapeFromTarkov.exe','BepInEx/plugins/spt/spt-core.dll',
        'BepInEx/plugins/Same/Same.dll','user/mods/Same/package.json'])write(path.join(game,file),'{}')
    }
    const text=JSON.stringify(profile)
    write(path.join(root,'Profiles',prefix+'.json'),text)
    hostProfiles.push({prefix,id,checked:true,online:false,setup:{revision:createHash('sha256').update(text).digest('hex').toUpperCase()}})
  }
  const host={addEventListener:(_,fn)=>{hostReceive=fn},postMessage:packet=>{
    const text=JSON.stringify(packet.result)
    if(/PRIVATE_CANARY|lan10-|game\.ini|[a-f0-9]{64}/i.test(text))throw Error('Private worker fields leaked')
    process.stdout.write(text+'\n')
  }}
  const window={eccDiagnostic(){},async toolRequest(tool,p,data){
    const operation=data.operation+(data.op?'/'+data.op:'')
    const allowed={mc:['Inspect','Mod/Search','Mod/Identify'],hy:['Hytale/Files','Hytale/Toggle','Mod/Identify'],pz:['Inspect','PzMod/Disable','PzMod/Enable'],
      spt:['SptMod/List','SptMod/Disable','SptMod/Enable']}
    if(p.id==='mc')minecraftCalls.push(p.prefix+' '+operation)
    if(!allowed[p.id].includes(operation))unexpectedCalls++
    assert(tool==='game'&&hostProfiles.includes(p)&&allowed[p.id].includes(operation))
    // The page can read provider metadata. Keep provider work entirely in
    // memory and verify the actual command routed through the host adapter.
    if(operation==='Mod/Search'){
      assert.deepEqual({...data},{operation:'Mod',op:'Search',query:'fixture',page:1,packs:false})
      return {result:{items:[{id:123,name:'Fixture match',author:'Fixture',unapproved:'PRIVATE_CANARY'}],more:false}}
    }
    if(operation==='Mod/Identify'){
      assert.equal(data.automatic,true)
      assert.deepEqual(Object.keys(data).sort(),['automatic','gameVersion','loader','op','operation'])
      return {result:{items:[],needsKey:true}}
    }
    if(p.id==='spt'&&data.op!=='List')assert.equal(data.scope,'Server')
    const input=JSON.stringify({...data,prefix:p.prefix,profileRevision:p.setup.revision})
    const child=spawnSync(path.join(process.env.SystemRoot,'System32','WindowsPowerShell','v1.0','powershell.exe'),
      ['-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File',path.join(__dirname,'GameToolsBridge.ps1'),'-Root',root],
      {cwd:root,input,encoding:'utf8',windowsHide:true,timeout:35000,maxBuffer:4*1024*1024})
    if(child.status!==0)throw Error('Worker failed')
    const result=JSON.parse(child.stdout)
    if(!result.ok){
      console.error('Worker refused '+p.id+' '+operation)
      throw Error('Worker refusal')
    }
    return result
  }}
  vm.runInNewContext(between(read('header'),'function headerStatusFresh','function confirmedPlayerCount')+
    between(read('desktop'),'function serverLocked','if(nativeProfiles&&window.chrome?.webview)attachLanControls')+';attachLanControls(host)',
    {host,window,profiles:hostProfiles,performance,crypto:webcrypto,serverBatch:0,serverLost:false,serverStatusError:''})
  window.eccLanRequest=async op=>({allowed:op==='CheckWorkspace'})
  return ({prefix,input})=>{
    for(const profile of hostProfiles)profile.observedAt=Date.now()
    hostReceive({data:{type:'lan.dispatch',action:'workspace',id:webcrypto.randomUUID(),prefix,revision:input,expires:Date.now()+5000}})
  }
}
const minecraftCalls=[]
let unexpectedCalls=0
async function run({root,url,password,profiles}){
  assert(/^https:\/\/127\.0\.0\.1:\d+$/.test(url))
  assert(/^lan10-[a-f0-9]{32}$/.test(path.basename(path.dirname(root))))
  assert.equal(path.dirname(path.dirname(root)),path.join(__dirname,'Host','obj'))
  const dispatch=adapter(root,profiles)
  lines.on('line',line=>dispatch(JSON.parse(line)))
  const browser=await chromium.launch({channel:'msedge',headless:true,args:['--disable-background-networking','--disable-sync',
    '--no-first-run','--host-resolver-rules=MAP * ~NOTFOUND, EXCLUDE 127.0.0.1','--proxy-server=http://127.0.0.1:9',
    '--proxy-bypass-list=127.0.0.1']})
  const errors=[]
  try{
    async function login(username){
      stage='login '+username
      const context=await browser.newContext({ignoreHTTPSErrors:true,serviceWorkers:'block',viewport:{width:1440,height:960}})
      await context.route('**/*',route=>new URL(route.request().url()).origin===url?route.continue():route.abort())
      const page=await context.newPage()
      page.setDefaultTimeout(15000)
      page.on('pageerror',e=>errors.push(e.name))
      page.on('console',message=>{
        if(message.type()==='error'&&/content security policy/i.test(message.text()))errors.push('CSP')
      })
      await page.goto(url+'/ecc')
      assert.equal(await page.locator('#dashboard,#logs,#desk').count(),0)
      await page.fill('#username',username)
      await page.fill('#secret',password)
      await page.click('#connect')
      await page.waitForURL(url+'/desktop')
      await page.waitForSelector('main nav .game')
      const scripts=await page.locator('script[src]').evaluateAll(nodes=>nodes.map(n=>n.getAttribute('src')))
      assert.equal(scripts[0],'lan-session.js')
      assert(scripts.includes('desktop.js')&&!scripts.some(s=>s.endsWith('-preview.js')))
      assert.doesNotMatch(await page.locator('#feed').innerText(),/layout storage unavailable/i)
      const cookies=await context.cookies()
      assert(cookies.length===1&&cookies[0].secure&&cookies[0].httpOnly&&cookies[0].sameSite==='Strict')
      const state=await page.evaluate(()=>fetch('/api/status',{method:'POST',headers:{'Content-Type':'application/json'},body:'{}'}).then(r=>r.json()))
      assert(state.workspaceDevice&&!JSON.stringify(state).includes('PRIVATE_CANARY'))
      return {page,device:state.workspaceDevice,servers:state.servers.map(s=>s.prefix)}
    }
    const task=(session,prefix,op,args={},id=webcrypto.randomUUID(),device=session.device)=>session.page.evaluate(async body=>{
      const response=await fetch('/api/workspace',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(body)})
      return {status:response.status,view:response.ok?(await response.json()).view:undefined}
    },{op,prefix,family:'mods',device,id,args})
    const scoped=await login('operator'),admin=await login('delegate')
    assert.deepEqual(scoped.servers,['PZ'])
    assert.deepEqual(admin.servers,['HY'])
    stage='role denials'
    for(const session of [scoped,admin]){
      for(const op of ['list','identify','search','details','download','install','enable','disable','check','link','update']){
        assert.equal((await task(session,session.servers[0],op)).status,403)
      }
      await session.page.context().close()
    }
    const owner=await login('local'),other=await login('local')
    assert.notEqual(owner.device,other.device)
    stage='scope and replay'
    const nonce=webcrypto.randomUUID(),review=await task(owner,'PZ','list',{},nonce)
    assert.equal(review.status,200)
    assert.equal((await task(owner,'PZ','list',{},nonce)).status,409)
    assert.equal((await task(owner,'PZ','list',{},undefined,other.device)).status,403)
    const mutation={version:review.view.version,key:review.view.items[0].key,confirmed:true}
    assert.equal((await task(other,'PZ','disable',mutation)).status,409)
    assert.equal((await task(owner,'PZ2','disable',mutation)).status,409)
    assert.equal((await task(owner,'PZ','disable',{...mutation,confirmed:false})).status,409)
    stage='owner Minecraft read-only boundary'
    const mc=await task(owner,'MC','list')
    assert.equal(mc.status,200)
    assert.equal(mc.view.editable,false)
    assert.deepEqual(minecraftCalls,['MC Inspect'])
    const search=await task(owner,'MC','search',{version:mc.view.version,query:'fixture'})
    assert.equal(search.status,200)
    assert.equal(search.view.items[0].name,'Fixture match')
    assert(!JSON.stringify(search.view).includes('PRIVATE_CANARY'))
    const reads=['MC Inspect','MC Mod/Search']
    assert.deepEqual(minecraftCalls,reads)
    for(const op of ['details','download','install','enable','disable','check','link','update']){
      const attempt=await task(owner,'MC',op,{version:mc.view.version,confirmed:true,query:'fixture',key:'unused'})
      assert.equal(attempt.status,409)
      assert.deepEqual(minecraftCalls,reads)
    }
    const page=owner.page
    await other.page.context().close()
    await page.bringToFront()
    stage='session layout'
    await page.evaluate(async()=>{
      const profile={id:'mc',prefix:'MC'}
      window.eccLayout.get(profile).wallpaper='aurora'
      await window.eccLayout.save(profile)
    })
    await page.reload()
    await page.waitForSelector('main nav .game')
    assert(await page.evaluate(()=>window.eccLayout.get({id:'mc',prefix:'MC'}).wallpaper==='aurora'&&
      window.eccLayout.get({id:'mc',prefix:'MC2'}).wallpaper===undefined&&
      Object.keys(localStorage).every(key=>!key.startsWith('ecc.lan.layout.'))))
    const pathFor=(prefix,file)=>path.join(root,'Games',prefix,file)
    const file=(prefix,leaf)=>fs.readFileSync(pathFor(prefix,leaf),'utf8')
    const original=file('PZ2','cache/Server/game.ini')
    assert.equal(file('PZ','cache/Server/game.ini'),original)
    for(const prefix of ['MC','MC2','SPT','PZ','HY']){
      stage='browser list '+prefix
      await page.locator('main nav .game').filter({hasText:new RegExp('^'+prefix+'$')}).click()
      assert.equal(await page.locator('#control .joinInfo button').count(),0)
      assert.match(await page.locator('#control .joinInfo').innerText(),/server PC/)
      const name={mc:'Minecraft Mods',spt:'SPT Mods',pz:'Mods & Workshop',hy:'Hytale Mods'}[profiles[prefix]]
      await page.locator('#shortcuts button').getByText(name,{exact:true}).click()
      const win=page.locator('#desk .window[data-name="'+name+'"]:visible .gt.gt-native')
      const button=action=>win.locator('[data-mod-action='+action+']')
      await win.locator('.mv-catalog .mv-row').first().waitFor()
      assert(await win.locator('.mv-tabs [data-tab=Installed]').isVisible())
      if(prefix.startsWith('MC')){
        assert((await win.textContent()).includes(prefix+'.jar'))
        assert.equal(await button('disable').count(),0)
        assert.equal((await task(owner,prefix,'manage')).status,400)
        continue
      }
      if(prefix==='SPT'){
        assert((await win.textContent()).includes('Client · Same'))
        await win.locator('.mv-row').filter({hasText:'Client · Same'}).click()
        assert.equal(await button('disable').count(),0)
        const back=win.locator('.mv-back')
        if(await back.isVisible())await back.click()
        await win.locator('.mv-row').filter({hasText:'Server · Same'}).click()
        assert.equal(await button('install').count(),0)
      }
      const verify=enabled=>{
        if(prefix==='SPT'){
          assert.equal(fs.existsSync(pathFor('SPT','user/mods/Same/package.json')),enabled)
          assert.equal(fs.existsSync(pathFor('SPT','user/ECC-disabled-mods')),false)
          const disabledRoot=path.join(root,'Requirements','GameWork','DisabledMods')
          const parked=fs.existsSync(disabledRoot)&&fs.readdirSync(disabledRoot).some(scope=>
            fs.existsSync(path.join(disabledRoot,scope,'SptServer','Same','package.json')))
          assert.equal(parked,!enabled)
          assert.equal(file('SPT','BepInEx/plugins/Same/Same.dll'),'{}')
        }else if(prefix==='PZ'){
          assert.equal(file('PZ','cache/Server/game.ini'),enabled?original:original.replace('Mods=Same','Mods='))
          assert.equal(file('PZ2','cache/Server/game.ini'),original)
        }else{
          assert.equal(fs.existsSync(pathFor('HY','mods/HY.jar')),enabled)
          assert.equal(file('HY',(enabled?'mods/':'mods_disabled/')+'HY.jar'),'inert fixture')
        }
      }
      stage='cancel '+prefix
      assert.equal(await button('disable').count(),1)
      await button('disable').click()
      await page.click('#toolCancel')
      verify(true)
      for(const action of ['disable','enable']){
        stage='confirm '+prefix+' '+action
        await button(action).click()
        await page.waitForSelector('#toolReview[open]')
        assert((await page.textContent('#toolImpact')).includes(prefix+' · '))
        await page.click('#toolConfirm')
        await button(action==='disable'?'enable':'disable').waitFor()
        verify(action==='enable')
      }
    }
    stage='logout'
    assert.equal(file('MC','mods/MC.jar'),'inert fixture')
    assert.equal(file('MC2','mods/MC2.jar'),'inert fixture')
    assert.deepEqual(minecraftCalls,[...reads,'MC Inspect','MC Mod/Identify','MC2 Inspect','MC2 Mod/Identify'])
    await page.click('#accountMenu summary')
    await page.click('#disconnect')
    await page.waitForURL(url+'/ecc')
    await page.waitForSelector('#login')
    assert.equal((await task(owner,'MC','list')).status,401)
    assert.deepEqual(errors,[])
    assert.equal(unexpectedCalls,0)
    console.error('PASS Edge loopback sign-in, 22 non-owner denials, replay/device/profile boundaries, cancellation, two read-only Minecraft inventories, Inspect, offline Mod/Search and Mod/Identify, eight Owner refusals, SPT/PZ/Hytale disable and enable, client and peer file preservation, logout.')
  }finally{await browser.close()}
}
lines.once('line',line=>run(JSON.parse(line)).then(()=>process.exit(0)).catch(error=>{
  // Never emit HTTP bodies, generated credentials, IPC payloads or page traces.
  console.error('FAIL '+stage+' '+error.name+' '+(error.stack?.match(/LanHttps\.cjs:\d+/)?.[0]||''))
  process.exit(1)
}))
