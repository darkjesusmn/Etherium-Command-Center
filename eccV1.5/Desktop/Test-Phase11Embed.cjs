// Offline DOM tests of both production composers. Every send ends at a fixture adapter.
const assert=require('node:assert/strict')
const fs=require('node:fs'),path=require('node:path')
const {chromium}=require('playwright')
const source=name=>fs.readFileSync(path.join(__dirname,'Web',name),'utf8')
const desktop=source('index.html').replace(/<script defer src="(?:browser|settings)-preview.js"><\/script>/g,'')
  .replace('<script defer src="diagnostics.js">','<script defer src="lan-session.js"></script><script defer src="diagnostics.js">')
  .replace('</body>','<template id="lanControls">'+source('remote.html').split('<body>')[1].split('</body>')[0]+'</template></body>')
const assets=new Set([...desktop.matchAll(/(?:href|src)="([\w-]+\.(?:css|js|svg))"/g)].map(m=>m[1]))
async function reconnect(browser,png){
  const page=await browser.newPage({viewport:{width:1440,height:960}})
  const errors=[],sends=[]
  let username='first',offline=false,revoked=false
  page.setDefaultTimeout(7000)
  page.on('pageerror',e=>errors.push(e.message))
  await page.route('**/*',async route=>{
    const request=route.request(),url=new URL(request.url()),name=url.pathname.slice(1)
    if(url.origin!=='https://fixture.invalid'){errors.push('Unexpected origin');return route.abort()}
    if(name==='desktop')return route.fulfill({contentType:'text/html',body:desktop})
    if(name==='lan-session.js')return route.fulfill({contentType:'application/javascript',body:source('remote.js')})
    if(assets.has(name))return route.fulfill({path:path.join(__dirname,'Web',name)})
    if(name.endsWith('.png'))return route.fulfill({contentType:'image/png',body:Buffer.from(png,'base64')})
    if(name==='ecc'||/^[a-z-]+\.(js|css|svg)$/.test(name))
      return route.fulfill({path:path.join(__dirname,'Web',name==='ecc'?'remote.html':name)})
    if(name==='api/status'){
      if(revoked)return route.fulfill({status:401})
      if(offline)return route.fulfill({status:503})
      return route.fulfill({json:{ok:true,ecc:true,metrics:{samples:[]},showLogs:true,canJournal:true,username,role:'Owner',workspaceDevice:'session-'+username,servers:[],logs:[]}})
    }
    if(name==='api/journal')return route.fulfill({json:{ok:true,events:[{stamp:Date.now(),level:'ERROR',text:'Join lookup failed.'}]}})
    if(name==='api/workspace'){
      const {family,op,args,device}=request.postDataJSON()
      if(family==='social')return route.fulfill({json:{ok:true,view:{connected:true,targets:[],messages:[]}}})
      if(family==='integration'&&op==='embeds')return route.fulfill({json:{ok:true,view:{connected:true,revision:'fixture',
        botName:'Fixture bot',targets:[{name:'Fixture channel',id:'123456789012345678'}]}}})
      if(family==='integration'&&op==='embed-send'){
        sends.push({args,device})
        return route.fulfill({status:503})
      }
    }
    // Other desktop widgets are offline in this fixture.
    return route.fulfill({status:204})
  })
  await page.goto('https://fixture.invalid/desktop')
  await page.click('#openJournal',{timeout:5000})
  await page.locator('.ej-list').getByText('Join lookup failed.').waitFor({timeout:5000})
  await page.keyboard.press('Escape')
  const open={click:async()=>{
    await page.click('main>nav button[data-tip=Discord]')
    await page.locator('#discord .edc-tabs').getByText('Send embed').click()
  }}
  await open.click()
  const win=page.locator('#discord .edc-embed-editor')
  const title=win.locator('[name=title]')
  await title.fill('Private first draft')
  assert(await win.locator('.ee-shell').evaluate(n=>n.clientWidth>400&&n.querySelector('.ee-count').clientHeight<35),'Full LAN editor collapsed')
  await win.getByRole('button',{name:'Thumbnail',exact:true}).click()
  await win.locator('.ee-thumbnail-controls input[type=file]').setInputFiles({name:'fixture.png',mimeType:'image/png',buffer:Buffer.from(png,'base64')})
  const img=win.locator('.ee-thumbnail img')
  await img.waitFor()
  {
    await win.getByRole('button',{name:'Reload',exact:true}).click()
    await page.click('#toolCancel')
    assert.equal(await title.inputValue(),'Private first draft')
    assert.equal(await img.getAttribute('src'),'data:image/png;base64,'+png)
  }
  const send=win.getByRole('button',{name:'Send embed',exact:true})
  await send.click()
  await page.click('#toolCancel')
  assert.equal(sends.length,0)
  await send.click()
  await page.click('#toolConfirm')
  await win.getByText(/Delivery unconfirmed/).waitFor()
  assert.equal(sends.length,1)
  assert.equal(sends[0].device,'session-first')
  assert.equal(sends[0].args.confirmed,true)
  assert.deepEqual(sends[0].args.attachments,{thumbnail:png})
  offline=true
  await page.waitForResponse(r=>r.url().endsWith('/api/status')&&r.status()===503)
  assert.equal(sends.length,1)
  offline=false
  await title.waitFor()
  assert.equal(await title.inputValue(),'Private first draft')
  assert.equal(await img.getAttribute('src'),'data:image/png;base64,'+png)
  username='second'
  await page.waitForEvent('load')
  assert.equal(await win.count(),0)
  await open.click()
  await title.waitFor()
  assert.equal(await title.inputValue(),'')
  assert.equal(await img.getAttribute('src'),null)
  revoked=true
  await page.locator('#login').waitFor()
  assert.equal(await win.count(),0)
  assert.equal(sends.length,1)
  assert.deepEqual(errors,[])
  await page.close()
  console.log('PASS mocked full LAN app, confirmation cancel, one failed send, draft after transient outage, account switch and revocation')
}
async function test(){
  const channel=process.argv.includes('--chrome')?'chrome':'msedge'
  const browser=await chromium.launch({channel,headless:true,args:['--disable-background-networking']})
  try{
    const failures=[]
    async function open(lan,rule=false,missing=false){
      const p=await browser.newPage({viewport:{width:lan?360:1190,height:900},hasTouch:lan})
      p.on('pageerror',e=>failures.push(e.message))
      p.setDefaultTimeout(3500)
      await p.route('**/*',route=>{
        const url=new URL(route.request().url())
        if(url.origin!=='https://fixture.invalid'){failures.push(url.origin);return route.abort()}
        if(url.pathname.endsWith('patch.png'))return route.fulfill({contentType:'image/png',
          body:Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=','base64')})
        return route.fulfill({contentType:'text/html',body:'<!DOCTYPE html><main class="workspaceTool windowBody"></main>'})
      })
      await p.goto('https://fixture.invalid/')
      for(const name of [...(lan?['remote']:['desktop','discord']),'embed-editor','personalize'])
        await p.addStyleTag({content:source(name+'.css')})
      await p.addScriptTag({content:source('embed-editor.js')})
      await p.addScriptTag({content:`
        const logs=[],calls=[],id='123456789012345678',body=document.querySelector('main')
        const data={connected:true,botName:'Test Bot',revision:'r',targets:[{id,name:'#fixture'}],
          settings:{channelId:id,channels:[{id}],replies:[],commandPrefix:'!'}}
        const rule={id:'fake',trigger:'hello',channelId:${missing?'id+"1"':'id'},response:'Hello {user}',category:'Social',roleIds:[id],
          embed:{title:'Welcome',image:'https://example.invalid/test.png',thumbnail:'patch'}}
        window.eccDiagnostic=(...args)=>logs.push(args)
        const ico=()=>'',discordChannelLabel=()=>'#fixture'
        const draft=document.createElement('textarea')
        draft.value='Starting draft'
        window.discordRequest=async(op,args)=>{calls.push({op,args});if(calls.length===1)throw Error('Simulated failure.');return data}
      `})
      if(lan){
        const src=source('remote.js').replaceAll('\r\n','\n')
        const part=(a,b)=>{const i=src.indexOf(a),j=src.indexOf(b,i);assert(i>=0&&j>i);return src.slice(i,j)}
        await p.addScriptTag({content:`
          const add=(tag,parent,label='')=>{const n=document.createElement(tag);n.textContent=label;parent.append(n);return n}
          const text=(n,v)=>n.textContent=v,app='embeds',compose=null
          ${part('    const status=add(\'div\',body),panel=add(\'div\',body)','    async function run(op,args={},review=')}
          const run=(op,args)=>calls.push({op,args})
          ${part('    function editor(data,rule){','    run(app)\n')}
          editor(data,${rule?'rule':'null'})
        `})
      }else{
        await p.addScriptTag({content:source('discord.js').replace('return {mount,mountLan,update,',
          'return {showRule(r){root=document.body;editor(r);root=null},mount,mountLan,update,')})
        await p.evaluate(isRule=>{
          eccDiscord.update(data)
          if(isRule){data.settings.replies=[rule];eccDiscord.showRule(rule)}
          else eccDiscord.composeEmbed(draft)
        },rule)
      }
      await p.waitForSelector('.ee-card')
      assert.match(await p.locator('.ee-message').innerText(),missing?/Channel unavailable/:/Test Bot.*[\s\S]*#fixture/)
      return p
    }
    const btn=(p,name)=>p.getByRole('button',{name,exact:true})
    const desktop=await open(false)
    const title=desktop.locator('[name=embedTitle]')
    await title.fill('Fixture announcement')
    await desktop.locator('[name=embedDescription]').fill('News')
    await desktop.locator('[name=embedFooter]').fill('Footer')
    await desktop.locator('[name=embedColor]').fill('#dd8855')
    assert.equal(await desktop.locator('.ee-card').evaluate(card=>{
      const r=card.getBoundingClientRect()
      return document.elementFromPoint(r.left+2,r.top+20).name
    }),'embedColor')
    await btn(desktop,'Add field').click()
    await btn(desktop,'Send embed').click()
    assert.match(await desktop.locator('output').innerText(),/name and value/)
    await desktop.locator('[name=fieldName]').fill('Time')
    await desktop.locator('[name=fieldValue]').fill('Tomorrow')
    await desktop.getByLabel('Inline').check()
    const png=await desktop.evaluate(()=>{
      const c=document.createElement('canvas')
      c.width=42;c.height=17
      c.getContext('2d').fillRect(0,0,42,17)
      return ['image/png','image/jpeg'].map(type=>c.toDataURL(type).split(',')[1])
    })
    const file=(i,buffer=Buffer.from(png[i],'base64'))=>({name:'private-file.'+(i?'jpg':'png'),mimeType:i?'image/jpeg':'image/png',buffer})
    async function picker(p,slot,image){
      await btn(p,slot).click()
      const [next]=await Promise.all([p.waitForEvent('filechooser'),p.getByRole('button',{name:/^(Upload|Replace)$/}).click()])
      await next.setFiles(image)
    }
    const thumb=desktop.locator('.ee-thumbnail img'),image=desktop.locator('.ee-image img')
    await picker(desktop,'Thumbnail',file(0))
    await thumb.waitFor()
    await desktop.locator('.ee-image').evaluate((slot,b64)=>{
      const dataTransfer=new DataTransfer()
      dataTransfer.items.add(new File([Uint8Array.from(atob(b64),c=>c.charCodeAt(0))],'private.jpg',{type:'image/jpeg'}))
      slot.dispatchEvent(new DragEvent('drop',{bubbles:true,cancelable:true,dataTransfer}))
    },png[1])
    await image.waitFor()
    await picker(desktop,'Image',file(0,Buffer.from('not a PNG')))
    await desktop.getByText(/Could not replace image/).waitFor()
    assert.equal(await image.getAttribute('src'),'data:image/jpeg;base64,'+png[1])
    await desktop.locator('.ee-image-controls input[type=file]').setInputFiles(file(0,Buffer.alloc(2097153)))
    await desktop.getByText(/Could not replace image/).waitFor()
    const large=Buffer.from(png[0],'base64')
    large.writeUInt32BE(4097,16)
    await desktop.locator('.ee-image-controls input[type=file]').setInputFiles(file(0,large))
    await desktop.getByText(/Could not replace image/).waitFor()
    await btn(desktop,'Clean preview').click()
    const preview=await desktop.locator('.ee-message').innerText()
    for(const value of ['Starting draft','Fixture announcement','Time','Tomorrow','News','Footer'])assert(preview.includes(value),value+' missing from '+preview)
    assert.doesNotMatch(preview,/Upload|Patch artwork|Thumbnail|Remove field|Add field/)
    assert.equal(await desktop.locator('.ee-message :is(input,textarea):visible').count(),0)
    await btn(desktop,'Send embed').click()
    await desktop.locator('output').filter({hasText:'Simulated failure'}).waitFor()
    const sent=await desktop.evaluate(()=>calls[0].args)
    assert.deepEqual(sent.attachments,{thumbnail:png[0],image:png[1]})
    assert.equal(sent.embed.image,'upload')
    assert.equal(sent.embed.color,'#dd8855')
    assert.equal(sent.embed.thumbnail,'upload')
    assert.equal(sent.embed.fields[0].inline,true)
    assert.doesNotMatch(JSON.stringify(sent),/private-file|Add field|data:image/)
    await btn(desktop,'Edit message').click()
    assert.equal(await title.inputValue(),'Fixture announcement')
    await picker(desktop,'Image',file(0))
    await desktop.waitForFunction(()=>document.querySelector('.ee-image img').src.startsWith('data:image/png'))
    await btn(desktop,'Image').focus()
    await desktop.keyboard.press('Enter')
    await desktop.keyboard.press('Tab')
    assert.equal(await desktop.evaluate(()=>document.activeElement.textContent),'Patch artwork')
    await desktop.keyboard.press('Space')
    assert.match(await image.getAttribute('src'),/patch.png$/)
    assert.equal(await thumb.getAttribute('src'),'data:image/png;base64,'+png[0])
    await btn(desktop,'Send embed').click()
    await desktop.locator('dialog').waitFor({state:'detached'})
    assert.deepEqual(await desktop.evaluate(()=>calls[1].args.attachments),{thumbnail:png[0]})
    assert.equal(await desktop.evaluate(()=>draft.value),'')
    assert.deepEqual(await desktop.evaluate(()=>[...new Set(logs.map(v=>v[0]))].sort()),['CONTEXT','DEBUG','ERROR','PERF'])
    assert.doesNotMatch(await desktop.evaluate(()=>JSON.stringify(logs)),/Fixture announcement|private-file|base64/)
    const lan=await open(true)
    const shared=await open(true)
    await shared.evaluate(()=>{document.querySelector('main').className='edc-card edc-embed-editor'})
    for(const name of ['desktop','discord','remote','embed-editor','personalize'])
      await shared.addStyleTag({content:source(name+'.css')})
    for(const width of [893,360,1366]){
      await shared.setViewportSize({width,height:600})
      assert(await shared.locator('.ee-shell').evaluate(n=>{
        const count=n.querySelector('.ee-count')
        return n.clientWidth>250&&n.scrollWidth<=n.clientWidth+1&&count.clientHeight<35
      }),'Collapsed Send embed editor at '+width)
    }
    await shared.close()
    if(process.argv.includes('--capture'))await lan.screenshot({path:path.join(__dirname,'Host','obj','Phase11Embed-narrow.png'),fullPage:true})
    await lan.locator('[name=title]').fill('LAN draft')
    await btn(lan,'Send embed').tap()
    assert(!('attachments'in await lan.evaluate(()=>calls[0].args)))
    await picker(lan,'Image',file(1))
    await lan.locator('.ee-image img').waitFor()
    await picker(lan,'Image',[])
    await btn(lan,'Image').tap()
    await btn(lan,'Thumbnail').tap()
    await btn(lan,'Patch artwork').tap()
    await btn(lan,'Send embed').tap()
    assert.deepEqual(await lan.evaluate(()=>calls[1].args.attachments),{image:png[1]})
    await btn(lan,'Thumbnail').tap()
    await btn(lan,'Remove').tap()
    assert.equal(await lan.locator('.ee-image img').getAttribute('src'),'data:image/jpeg;base64,'+png[1])
    assert.equal(await lan.locator('[name=title]').inputValue(),'LAN draft')
    assert(await lan.locator('.ee-form').evaluate(n=>n.scrollWidth<=n.clientWidth+1))
    const other=await open(true)
    assert.equal(await other.locator('[name=title]').inputValue(),'')
    assert.equal(await other.locator('.ee-image img').getAttribute('src'),null)
    await other.close()
    await btn(lan,'Cancel').tap()
    assert.equal(await lan.locator('[name=title]').inputValue(),'')
    assert.equal(await lan.locator('.ee-image img').getAttribute('src'),null)
    const reply=await open(true,true)
    assert.equal(await reply.locator('input[type=file]').count(),0)
    await btn(reply,'Image').tap()
    assert.equal(await reply.locator('[name=imageUrl]').inputValue(),'https://example.invalid/test.png')
    await btn(reply,'Patch artwork').tap()
    await btn(reply,'Thumbnail').tap()
    await btn(reply,'Remove').tap()
    await btn(reply,'Clean preview').tap()
    assert.match(await reply.locator('.ee-message').innerText(),/Hello Player/)
    await btn(reply,'Save reply').tap()
    const rule=await reply.evaluate(()=>calls[0].args.rule)
    assert.equal(rule.embed.thumbnail,'')
    assert.equal(rule.embed.image,'patch')
    assert.equal(rule.category,'Social')
    assert.deepEqual(rule.roleIds,['123456789012345678'])
    assert.equal(rule.response,'Hello {user}')
    const edit=await open(false,true)
    const roles=edit.locator('[name=roleIds]')
    await roles.fill('123456789012345678,123456789012345678')
    await btn(edit,'Save reply').click()
    assert.match(await edit.locator('output').innerText(),/distinct role IDs/)
    await roles.fill('123456789012345678, 123456789012345679')
    await edit.locator('[name=embedDescription]').fill('x'.repeat(4096))
    await edit.locator('[name=embedFooter]').fill('x'.repeat(2048))
    await btn(edit,'Save reply').click()
    assert.match(await edit.locator('output').innerText(),/6,000/)
    await edit.locator('[name=embedDescription]').fill('Testing')
    await edit.locator('[name=embedFooter]').fill('Footer')
    await btn(edit,'Image').click()
    await btn(edit,'Remove').click()
    await btn(edit,'Thumbnail').click()
    await btn(edit,'HTTPS image').click()
    await edit.locator('[name=thumbnailUrl]').fill('http://example.invalid/bad')
    await btn(edit,'Save reply').click()
    assert.match(await edit.locator('output').innerText(),/HTTPS/)
    await edit.locator('[name=thumbnailUrl]').fill('https://example.invalid/good')
    if(process.argv.includes('--capture'))await edit.screenshot({path:path.join(__dirname,'Host','obj','Phase11Embed-wide.png')})
    await edit.getByLabel('Rich embed').uncheck()
    assert.equal(await edit.locator('.ee-card').isVisible(),false)
    await edit.getByLabel('Rich embed').check()
    assert.equal(await edit.locator('[name=thumbnailUrl]').inputValue(),'https://example.invalid/good')
    await btn(edit,'Save reply').click()
    const saved=await edit.evaluate(()=>calls[0].args.settings.replies[0])
    assert.equal(saved.embed.image,'')
    assert.equal(saved.embed.thumbnail,'https://example.invalid/good')
    assert.deepEqual(saved.roleIds,['123456789012345678','123456789012345679'])
    for(const lan of [false,true]){
      const stale=await open(lan,true,true)
      // Navigate from the first control using only the keyboard. Start with
      // an existing Patch thumbnail and an HTTPS image, then swap just the image.
      for(const slot of ['Thumbnail','Image']){
        const choose=btn(stale,slot)
        for(let i=0;i<40&&!await choose.evaluate(el=>el===document.activeElement);i++)
          await stale.keyboard.press('Tab')
        assert(await choose.evaluate(el=>el===document.activeElement))
        await stale.keyboard.press('Enter')
        await stale.keyboard.press('Tab')
        assert.equal(await stale.evaluate(()=>document.activeElement.textContent),'Patch artwork')
        await stale.keyboard.press('Space')
      }
      assert.equal(await stale.locator('.ee-slot img:visible').count(),2)
      await btn(stale,'Save reply').click()
      await stale.getByText(/saved channel is unavailable/).waitFor()
      assert.equal(await stale.evaluate(()=>calls.length),0)
      await stale.locator('[name=channelId]').selectOption({index:1})
      await btn(stale,'Save reply').click()
      assert.equal(await stale.evaluate(()=>calls[0].args.rule?.channelId??calls[0].args.settings.replies[0].channelId),'123456789012345678')
      await stale.close()
    }
    assert.deepEqual(failures,[])
    console.log('PASS offline '+channel+' desktop and LAN composers, input and touch emulation, media isolation, previews, roles, cancellation, failed delivery and four log levels')
    await reconnect(browser,png[0])
  }finally{await browser.close()}
}
test().catch(error=>{console.error(error);process.exitCode=1})
