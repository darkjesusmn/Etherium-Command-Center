// Offline browser fixture for the real settings category and shared account editor.
const assert=require('node:assert/strict')
const path=require('node:path')
const {chromium}=require('playwright')
const web=name=>path.join(__dirname,'Web',name)
async function test(){
  const browser=await chromium.launch({channel:'msedge',headless:true})
  try{
    const page=await browser.newPage()
    page.setDefaultTimeout(3000)
    const errors=[]
    page.on('pageerror',e=>errors.push(e.message))
    await page.setContent('<button id="updateBadge"></button><button id="openJournal"></button><section id="globalSettings"></section>')
    await page.evaluate(()=>{
      const defaults={role:'Observer',profiles:['MC'],actions:['status','logs'],avatar:'user',theme:'system',compact:false,tv:false,libraries:[]}
      const users=['alpha','beta'].map(username=>({...defaults,username,devices:[],disabled:username==='beta'}))
      const view={defaults,users,isOwner:true,hasOwner:true,addresses:['192.168.1.2'],canSetDefaults:true}
      const calls=[],logs=[]
      Object.assign(window,{view,calls,logs,nativeProfiles:true,eccProfileStore:true,profiles:[{prefix:'MC',profile:'Test server'}],
        settingsNav:null,showSection(){},ico:()=>'',eccDiagnostic:(...args)=>logs.push(args),
        settingsRequest:async()=>({values:{},defaults:{},revision:1}),
        eccLanRequest:async(op,ip,data)=>{
          calls.push({op,ip,data})
          if(op==='CheckAddress')return {message:'Fixture address checked'}
          if(op==='Bulk'){
            if(data.role==='Viewer')throw Error('Fixture denial')
            return {...view,users:users.map(u=>({...u,...data}))}
          }
          return view
        }})
      window.chrome.webview={postMessage(){}}
    })
    for(const name of ['settings.css','lan-users.css'])await page.addStyleTag({path:web(name)})
    for(const name of ['settings-preview.js','lan-users.js','settings.js'])await page.addScriptTag({path:web(name)})
    await page.evaluate(()=>window.eccSettings.mount(globalSettings,'browser'))
    const click=name=>page.getByRole('button',{name,exact:true}).first().click()
    const label=name=>page.getByLabel(name,{exact:true})
    const last=()=>page.evaluate(()=>calls.at(-1))
    const names=page.getByLabel(/Browser name/)
    await names.fill('My Game Room')
    assert.ok(await page.getByText(/https:\/\/my-game-room\.home\.arpa:58443/).count())
    await names.fill('https://ECC:50443/ecc, games.lan, ECC.home.arpa')
    await label('HTTPS port').fill('50443')
    await click('Check address')
    assert.deepEqual(await last(),{op:'CheckAddress',ip:'192.168.1.2',data:{port:50443,aliases:['ecc.home.arpa','games.home.arpa']}})
    assert.equal(await label('HTTPS port').inputValue(),'50443')
    await click('New account defaults')
    await label('Role').selectOption('Administrator')
    await label('Manage users').check()
    await label('Avatar ID').fill('fox')
    await label('Theme').selectOption('dark')
    await label('Compact layout').check()
    assert.equal(await label('Limit MC').isVisible(),true)
    await label('Limit MC').check()
    for(const id of ['start','stop','restart'])await label('MC '+id).uncheck()
    await click('Save defaults')
    assert.equal(await label('HTTPS port').inputValue(),'50443')
    const defaults=await last()
    assert.equal(defaults.op,'Defaults')
    assert.deepEqual(defaults.data,{role:'Administrator',profiles:['MC'],actions:['status','logs','start','stop','restart'],
      avatar:'fox',theme:'dark',compact:true,manageUsers:true,tv:false,libraries:[],overrides:{MC:['status','logs']}})
    await label('Select all').check()
    await click('Bulk edit (2)')
    await label('Role').selectOption('Viewer')
    await click('Preview changes')
    await page.getByText('Fixture denial').waitFor()
    await label('Role').selectOption('Operator')
    await label('Test server [MC]').check()
    await label('stop').uncheck()
    await label('restart').uncheck()
    await click('Preview changes')
    const proposal=await last()
    assert.equal(proposal.data.preview,true)
    assert.deepEqual(proposal.data.actions,['status','logs','start'])
    assert.deepEqual(proposal.data.usernames,['alpha','beta'])
    assert.match(await page.locator('.lu-preview').innerText(),/alpha.*Operator.*start/s)
    assert.match(await page.locator('.lu-preview').innerText(),/beta.*Disabled/s)
    await click('Back')
    await label('logs').uncheck()
    await click('Preview changes')
    await click('Apply changes')
    const {preview,...approved}=proposal.data
    assert.deepEqual((await last()).data,{...approved,actions:['status','start']})
    await page.evaluate(()=>Object.assign(view,{running:true,url:'https://192.168.1.2:50443/',aliases:['ecc.home.arpa']}))
    await click('Refresh')
    await click('Cancel')
    assert.equal(await label('HTTPS port').inputValue(),'50443')
    await click('Refresh')
    await page.locator('.gs-dialog').getByRole('button',{name:'Discard'}).click()
    assert(!await page.evaluate(()=>eccSettings.hasDraft()))
    await click('Check address')
    assert.deepEqual(await last(),{op:'CheckAddress',ip:'192.168.1.2',data:{port:50443,aliases:['ecc.home.arpa']}})
    await page.addStyleTag({path:web('remote.css')})
    await page.evaluate(()=>{
      const host=document.createElement('main')
      document.body.replaceChildren(host)
      document.body.className='light'
      window.cleanup=eccLanUsers(host,eccLanRequest,{...view,profiles,isOwner:false,actorActions:['status'],actorTv:false})
    })
    await page.setViewportSize({width:360,height:760})
    await click('Edit')
    assert.deepEqual(await label('Role').locator('option').allTextContents(),['Observer','Moderator','Operator'])
    assert.equal(await label('logs').isVisible(),false)
    assert.equal(await label('TV access').isVisible(),false)
    assert.equal(await page.locator('dialog').evaluate(d=>d.scrollWidth<=d.clientWidth),true)
    await page.evaluate(()=>cleanup())
    assert.equal(await page.locator('dialog').count(),0)
    assert.deepEqual((await page.evaluate(()=>[...new Set(logs.map(l=>l[0]))])).sort(),['CONTEXT','DEBUG','ERROR','PERF'])
    assert.deepEqual(errors,[])
    console.log('PASS LAN address check, preferences, defaults, scoped roles, bulk review/back/apply, denial, cleanup and diagnostics')
  }finally{await browser.close()}
}
test().catch(e=>{console.error(e);process.exitCode=1})
