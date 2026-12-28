const fs=require('fs'),path=require('path'),os=require('os'),{spawn}=require('child_process'),{pathToFileURL}=require('url')
const wait=ms=>new Promise(r=>setTimeout(r,ms)),tmp=fs.mkdtempSync(path.join(os.tmpdir(),'ecc5b-'))
const child=spawn(process.env.ECC_TEST_CHROME||process.env.CHROME||path.join(process.env.ProgramFiles,'Google','Chrome','Application','chrome.exe'),['--headless=new','--disable-background-networking','--no-first-run','--disable-sync','--no-default-browser-check','--remote-debugging-port=0','--user-data-dir='+tmp,'about:blank'],{windowsHide:true,stdio:'ignore'})
async function main(){
const info=path.join(tmp,'DevToolsActivePort')
for(let i=0;i<100&&!fs.existsSync(info);i++)await wait(100)
const port=fs.readFileSync(info,'utf8').split('\n')[0]
const target=(await (await fetch('http://127.0.0.1:'+port+'/json/list')).json()).find(t=>t.type==='page')
const ws=new WebSocket(target.webSocketDebuggerUrl)
await new Promise(r=>ws.onopen=r)
let id=0,pending={},errors=[]
ws.onmessage=e=>{let m=JSON.parse(e.data);if(m.method==='Runtime.exceptionThrown')errors.push(m.params.exceptionDetails.exception?.description);if(m.id)pending[m.id](m)}
const call=(method,params={})=>new Promise(r=>{pending[++id]=r;ws.send(JSON.stringify({id,method,params}))}).then(m=>{if(m.error)throw Error(m.error.message);return m.result})
const js=async expression=>{let m=await call('Runtime.evaluate',{expression,returnByValue:true,awaitPromise:true});if(m.exceptionDetails)throw Error(m.exceptionDetails.exception.description);return m.result.value}
const size=(width,height)=>call('Emulation.setDeviceMetricsOverride',{width,height,mobile:false,deviceScaleFactor:1})
await call('Runtime.enable');await call('Network.enable');await call('Network.setBlockedURLs',{urls:['http://*','https://*']})
await size(1920,1080)
const home=pathToFileURL(path.resolve('Desktop/Web/index.html')).href
async function reset(){await call('Page.navigate',{url:home});await wait(900)}
await reset()
const check=async expr=>{if(!await js(expr))throw Error(expr)}
const palettes=['ECC Original','Neon Black','Inferno','Discord','TeamSpeak','Mumble','Codex Dark']
function checkPaletteBridge(){
  // Each call starts a new Windows PowerShell process. Only the disposable
  // settings root is writable here. The second SID is a fixture, not a login.
  const root=path.join(tmp,'palette-settings'),file=path.join(root,'Config','Settings.json')
  const other='S-1-5-21-1001-1002-1003-1004'
  fs.mkdirSync(path.dirname(file),{recursive:true})
  fs.writeFileSync(file,JSON.stringify({Theme:'Forest',DesktopThemes:{[other]:'Mumble'},privateMarker:'untouched'}))
  const request=body=>{
    const reply=JSON.parse(require('child_process').execFileSync('powershell.exe',
      ['-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File',path.join(__dirname,'SettingsBridge.ps1'),'-Root',root],
      {windowsHide:true,encoding:'utf8',input:JSON.stringify(body)}))
    if(JSON.stringify(reply).includes(other)||reply.result?.values?.privateMarker)throw Error('Private settings in bridge reply')
    return reply
  }
  const first=request({op:'Get'})
  if(first.result?.values.Theme!=='Forest')throw Error(first.error||'Legacy fallback')
  const save={op:'Save',revision:first.result.revision,values:{Theme:'Inferno'}}
  const saved=request(save)
  if(saved.result?.values.Theme!=='Inferno')throw Error(saved.error||'Bridge save')
  const reload=request({op:'Get'})
  if(reload.result?.values.Theme!=='Inferno'||reload.result.revision!==saved.result.revision)throw Error(reload.error||'Bridge reload')
  if(request({...save,values:{Theme:'Discord'}}).ok)throw Error('Stale save accepted')
  if(request({...save,revision:reload.result.revision,values:{DesktopThemes:{[other]:'Discord'}}}).ok)throw Error('Account map accepted')
  const disk=JSON.parse(fs.readFileSync(file,'utf8').replace(/^\uFEFF/,''))
  if(disk.Theme!=='Forest'||disk.privateMarker!=='untouched'||disk.DesktopThemes[other]!=='Mumble'||
     Object.keys(disk.DesktopThemes).length!==2||!Object.values(disk.DesktopThemes).includes('Inferno'))throw Error('Bridge account separation')
  console.log('PASS isolated SettingsBridge process reload, second SID preservation, legacy fallback, stale revision and private-map rejection')
}
// This fixture runs in the browser. Use actual game tools and log renderers so
// changes in markup, CSS specificity and component-local colors are covered.
function paletteFixture(){
  const panel=document.createElement('section')
  panel.className='window'
  panel.id='palette-fixture'
  panel.style.cssText='position:fixed;left:-200vw;top:0;width:600px;height:450px;overflow:hidden'
  document.body.append(panel)
  function content(){
    const body=document.createElement('div')
    body.className='content'
    panel.append(body)
    return body
  }
  for(const p of gameTemplates){
    const game={...p,tools:{}},quiet=()=>{}
    renderGameTool(content(),'Server Commands',game,quiet)
    if(p.special)renderGameTool(content(),p.special,game,quiet)
    if(['mc','hy','pz'].includes(p.id))renderGameTool(content(),'Item Spawner',game,quiet)
  }
  const levels=['WARN','ERROR','PERF','CONTEXT','DEBUG']
  const source={name:'Palette fixture',prefix:'TEST'}
  const live=content()
  for(const level of levels){
    appendEntry('Palette '+level,level,source.name,'12:00:00')
    live.append(logs.at(-1).row)
  }
  logExplorer(content(),source)
  const statuses=content()
  statuses.classList.add('gt','gt-native')
  statuses.innerHTML='<div class="gt-alert">Warning</div><button disabled>Unavailable</button><div class="cfgSettings"><input aria-invalid="true"></div>'
  const q=selector=>panel.querySelector(selector)
  const style=node=>getComputedStyle(node)
  const probe=document.createElement('span')
  panel.append(probe)
  const role=name=>{probe.style.color='var(--'+name+')';return style(probe).color}
  const canvas=document.createElement('canvas').getContext('2d',{willReadFrequently:true})
  const luminance=color=>{
    canvas.fillStyle=color
    canvas.fillRect(0,0,1,1)
    const [r,g,b]=Array.from(canvas.getImageData(0,0,1,1).data,n=>n/255).map(n=>n<=.04045?n/12.92:((n+.055)/1.055)**2.4)
    return .2126*r+.7152*g+.0722*b
  }
  return name=>{
    const expect=(actual,expected,label)=>{
      if(actual!==expected)throw Error([name,label,actual,'expected',expected].join(' '))
    }
    const contrast=(fg,bg,min,label)=>{
      const a=luminance(fg),b=luminance(bg),ratio=(Math.max(a,b)+.05)/(Math.min(a,b)+.05)
      if(ratio<min)throw Error(name+' '+label+' '+ratio.toFixed(2)+' '+fg+' on '+bg)
    }
    const text=role('palette-text'),muted=role('palette-muted'),base=role('palette-base'),panelColor=role('palette-panel')
    for(const surface of ['base','panel','raised','active','selected','caution']){
      const bg=role('palette-'+surface)
      for(const key of ['palette-text','palette-muted','palette-error','palette-warn','palette-good','palette-info','cyan','violet'])
        contrast(role(key),bg,4.5,key+' on '+surface)
      contrast(role('palette-focus'),bg,3,'focus on '+surface)
      if(['base','panel','raised'].includes(surface))contrast(role('palette-line'),bg,3,'border on '+surface)
    }
    for(const p of gameTemplates){
      const app=q('.gt[data-game="'+p.id+'"]')
      const banner=style(app.querySelector('.gt-banner'))
      expect(banner.color,text,p.id+' heading')
      expect(style(app.querySelector('.gt-banner span')).color,p.online?role('green'):muted,p.id+' connection')
      expect(banner.backgroundImage,style(document.querySelector('.gs-card')).backgroundImage,p.id+' surface')
      const search=style(app.querySelector('input[type=search]'))
      expect(search.backgroundColor,base,p.id+' search')
      contrast(search.color,search.backgroundColor,4.5,p.id+' search')
      const picked=style(app.querySelector('.gt-cards button.on'))
      expect(picked.backgroundColor,role('palette-selected'),p.id+' selected')
      contrast(picked.color,picked.backgroundColor,4.5,p.id+' selected')
    }
    for(const card of panel.querySelectorAll('.gt-inventory button:not(.on)')){
      expect(style(card).borderColor,role('line'),'inventory card')
      expect(style(card.querySelector('small')).color,muted,'inventory detail')
    }
    const disabled=style(statuses.querySelector('button'))
    expect(disabled.opacity,'1','disabled opacity')
    expect(disabled.color,muted,'disabled text')
    contrast(disabled.color,disabled.backgroundColor,4.5,'disabled')
    expect(style(statuses.querySelector('input')).borderColor,role('red'),'invalid')
    expect(style(q('.gt-alert')).color,role('palette-warn'),'warning')
    expect(style(q('.gt-alert')).backgroundColor,role('palette-caution'),'warning background')
    expect(style(document.querySelector('[role=tooltip]')).color,text,'tooltip')
    const button=document.querySelector('.gs-reset'),toggle=document.querySelector('[name=DesktopReduceMotion]')
    expect(button.matches(':hover'),true,'pointer hover')
    expect(style(button).backgroundColor,role('palette-active'),'hover surface')
    contrast(style(button).color,style(button).backgroundColor,4.5,'hover')
    expect(toggle.matches(':focus-visible'),true,'keyboard focus')
    expect(style(toggle).outlineColor,role('palette-focus'),'keyboard outline')
    const rows=panel.querySelectorAll('.logStudio .results button')
    expect(rows.length,levels.length,'log rows')
    const roles=['palette-warn','palette-error','violet','cyan','palette-info']
    rows.forEach((row,i)=>{
      const fg=style(row.querySelector('b')).color
      expect(fg,role(roles[i]),levels[i])
      expect(style(live.children[i].querySelector('b')).color,fg,'Live Logs '+levels[i])
      contrast(fg,i%2?panelColor:base,4.5,levels[i])
    })
  }
}
async function checkPalettes(){
  await js('switchDesktop(profiles[0])')
  await wait(150)
  await js("eccSettings.mount(settingsPage)")
  const pos=await js(`(()=>{
    document.querySelector('[data-page=appearance]').click()
    const button=document.querySelector('.gs-reset')
    const rect=button.getBoundingClientRect()
    document.querySelector('[name=Theme]').focus()
    return {x:rect.left+rect.width/2,y:rect.top+rect.height/2}
  })()`)
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...pos})
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Tab',code:'Tab',windowsVirtualKeyCode:9})
  await check(`(()=>{
    const theme=document.querySelector('[name=Theme]'),root=document.documentElement
    const modern=${JSON.stringify(palettes)}
    if(root.dataset.palette!==modern[0]||theme.value!==modern[0]||theme.options.length!==17)return false
    const selectors=['header','.gs-card','#feed','.gs-value select','#control','dialog','[role=tooltip]','.meter-menu']
    const verify=(${paletteFixture})()
    root.classList.add('reduce-motion')
    const surfaces=selectors.map(()=>new Set()),colors=new Set(),icons=new Set()
    const style=query=>getComputedStyle(document.querySelector(query))
    for(const [i,option] of [...theme.options].entries()){
      theme.value=option.value
      theme.dispatchEvent(new Event('input'))
      colors.add(style('header').background)
      if(i>=modern.length)continue
      if(root.dataset.palette!==modern[i])throw Error('Palette order or selection '+option.value)
      selectors.forEach((q,i)=>surfaces[i].add(style(q).background))
      verify(option.value)
      icons.add(style('#shortcuts button span').getPropertyValue('--ink'))
      const role=name=>getComputedStyle(root).getPropertyValue('--palette-'+name).trim()
      const roles=['base','panel','raised','line','text','muted','focus','good','warn','error','info']
      if(!roles.every(role)||new Set(['focus','good','warn','error','info'].map(role)).size!==5)throw Error('Missing or duplicate palette role '+option.value)
      if(i===1&&style('body').backgroundColor!=='rgb(0, 0, 0)')throw Error('Neon Black background')
    }
    document.querySelector('#palette-fixture').remove()
    root.classList.remove('reduce-motion')
    document.querySelector('.gs-discard').click()
    if(colors.size!==17||surfaces.some(set=>set.size!==7)||icons.size!==1)
      throw Error('Palette coverage '+JSON.stringify({headers:colors.size,surfaces:surfaces.map(s=>s.size),icons:icons.size}))
    return root.dataset.palette===modern[0]
  })()`)
}
if(process.argv.includes('--palettes')){
  await size(1240,680)
  await checkPalettes()
  for(const name of [...palettes.slice(1),palettes[0]]){
    await check(`(()=>{
      const preview=document.querySelector('.gs-card .gs-row button[aria-pressed]')
      if(preview?.getAttribute('aria-pressed')!=='false'||eccNavigation.enabled)return false
      preview.click()
      if(eccSettings.hasDraft()||preview.getAttribute('aria-pressed')!=='true'||!eccNavigation.enabled)return false
      const theme=document.querySelector('[name=Theme]')
      theme.value=${JSON.stringify(name)};theme.dispatchEvent(new Event('input'))
      document.querySelector('.gs-save').click()
      return true
    })()`)
    for(let i=0;i<50&&await js('eccSettings.hasDraft()');i++)await wait(50)
    await check('!eccSettings.hasDraft()')
    await reset()
    await check(`eccPreferences.Theme===${JSON.stringify(name)}&&document.documentElement.dataset.palette===eccPreferences.Theme&&!eccNavigation.enabled`)
    await js("eccSettings.mount(settingsPage,'appearance')")
  }
  if(errors.length)throw Error(errors.join())
  console.log('PASS 7 palettes, 8 surfaces, 11 game templates, log levels, focus, hover, disabled, legacy previews, icon color, discard, all palette reloads and session-only navigation preview')
  if(process.argv.includes('--palette-bridge'))checkPaletteBridge()
  await call('Browser.close').catch(()=>{});ws.close();return
}
if(process.argv.includes('--replies')){
  await js(`(()=>{
    const panel=document.createElement('div')
    panel.id='discord-test';document.body.append(panel)
    window.eccDiscord.mount(panel,profiles)
  })()`)
  await wait(300)
  await js("document.querySelectorAll('#discord-test .edc-tabs button')[2].click()")
  await check("document.querySelectorAll('#discord-test .edc-default').length===27")
  await js(`(()=>{
    document.querySelector('#discord-test .edc-default button').click()
    const form=document.querySelector('#discord-test dialog[open] form')
    form.elements.template.value='Hello · {message}'
    form.requestSubmit()
  })()`)
  await wait(350)
  await check("document.querySelector('#discord-test .edc-default small').textContent==='Hello · {message}'")
  const catalog=JSON.parse(require('child_process').execFileSync('powershell.exe',['-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File','Desktop/DiscordBridge.ps1'],
    {windowsHide:true,encoding:'utf8',input:JSON.stringify({action:'Variants',key:'online',game:''})+'\n'}))
  await js(`(()=>{
    const original=window.discordRequest
    window.discordRequest=async(op,data)=>op==='Variants'?(${JSON.stringify(catalog)}):original(op,data)
    document.querySelector('#discord-test .edc-lines').click()
  })()`)
  await wait(120)
  await check("document.querySelectorAll('.edc-variant textarea').length>10")
  await js(`(()=>{
    const field=document.querySelector('.edc-variant textarea')
    field.value='Testing {AppName}'
    field.oninput()
    field.form.requestSubmit()
  })()`)
  await wait(250)
  await check("document.querySelector('#discord-test .edc-lines').textContent.includes('1 edited')")
  await js("document.querySelector('#discord-test .edc-lines').click()")
  await wait(120)
  await check("document.querySelector('.edc-variant textarea').value==='Testing {AppName}'")
  await js("document.querySelector('.edc-variant button').click();document.querySelector('.edc-variant textarea').form.requestSubmit()")
  await wait(250)
  await check("!document.querySelector('#discord-test .edc-lines').textContent.includes('edited')")
  await js("document.querySelectorAll('#discord-test .edc-tabs button')[3].click()")
  await check("document.querySelector('#discord-test [name=token]').value===''&&document.querySelector('#discord-test [name=webhook]').value===''")
  if(errors.length)throw Error(errors.join())
  console.log('PASS Discord built-in listing, editor, save and empty credential replacement fields')
  await call('Browser.close').catch(()=>{});ws.close();return
}
if(process.argv.includes('--catalogs')){
  await check(`catalogSymbols.size===9&&[...catalogSymbols.keys()].every(id=>{
    const card=document.createElement('button')
    gameImages.icon(card,{id})
    return gameImages.hasArtwork({id})&&card.querySelector('.gt-symbol path')?.getAttribute('d').length>10
  })`)
  const root=path.join(tmp,'fixture'),folder=path.join(root,'Profiles')
  fs.mkdirSync(folder,{recursive:true})
  const toolSource=fs.readFileSync('Desktop/Web/tools.js','utf8')
  await js(`((nativeProfiles)=>{${toolSource};window.testCatalog=renderGameTool})(true)`)
  for(const [game,key,tab,count] of [['Minecraft','mc','Items',1283],['Hytale','hy','Items',405],['ProjectZomboid','pz','Items',4894],['ProjectZomboid','pz','Vehicles',241]]){
    const profile=JSON.stringify({GameName:game,KnownGame:game,Prefix:key,FolderPath:root})
    fs.writeFileSync(path.join(folder,key+'.json'),profile)
    const revision=require('crypto').createHash('sha256').update(profile).digest('hex').toUpperCase()
    const output=require('child_process').execFileSync('powershell.exe',['-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File','Desktop/CommandCatalog.ps1','-Root',root],
      {windowsHide:true,encoding:'utf8',maxBuffer:8*1024*1024,input:JSON.stringify({tab,prefix:key,offset:0,profileRevision:revision})})
    const reply=JSON.parse(output)
    if(!reply.ok||reply.result.total!==count)throw Error(reply.error||game+' catalog count '+reply.result.total)
    await js(`(()=>{
      const p=profiles.find(p=>p.id==='${key}')
      p.tools={'Server Commands':{tab:'${tab}'}}
      p.setup={revision:'fixture'}
      window.toolRequest=async()=>(${JSON.stringify(reply)})
      document.getElementById('catalog-test')?.remove()
      const panel=document.createElement('div')
      panel.id='catalog-test';panel.className='content'
      panel.style.cssText='position:fixed;inset:0;z-index:9999;overflow:auto'
      document.body.append(panel)
      testCatalog(panel,'${tab==='Vehicles'?'Vehicle Spawner':'Item Spawner'}',p,()=>{})
    })()`)
    await wait(450)
    await check("document.querySelectorAll('#catalog-test .gt-choices button').length===60&&[...document.querySelectorAll('#catalog-test .gt-thumbnail')].some(i=>i.naturalWidth>0)")
    await check(`(()=>{
      const panel=document.querySelector('#catalog-test'),get=s=>panel.querySelector(s)
      panel.style.width='340px'
      get('.gt-choices button').click()
      get('.gt-shelf button').click()
      const menu=get('.gt-shelf select[aria-label="Favorites and recent selections"]')
      if(menu.options.length!==3||menu.options[1].value!==menu.options[2].value)return false
      menu.selectedIndex=1;menu.onchange()
      return true
    })()`)
    await wait(100)
    await check(`(()=>{
      const panel=document.querySelector('#catalog-test'),get=s=>panel.querySelector(s)
      const manual=get('.gt-targets input:not(.gt-qty)'),qty=get('.gt-qty')
      manual.value='FixturePlayer';manual.oninput()
      qty.value='3';qty.oninput()
      if(!get('.gt-choices button.on')||get('.gt-shelf button').getAttribute('aria-pressed')!=='true')return false
      if(qty.hidden!==${tab==='Vehicles'}||panel.scrollWidth>panel.clientWidth+1)return false
      const preview=get('.gt-insert code').textContent
      return preview.includes('FixturePlayer')&&(qty.hidden||preview.endsWith('3'))&&!get('.gt-command-line').value
    })()`)
    console.log('PASS',game,tab,count,'catalog entries with decoded images')
  }
  if(errors.length)throw Error(errors.join())
  await call('Browser.close').catch(()=>{});ws.close();return
}
await check("!document.querySelector('.shell-actions')")
await js('showAgents()')
await wait(300)
for(const [provider,needle] of Object.entries({hermes:'8642',local:'11434',claude:'Anthropic',grok:'console.x.ai',chatgpt:'Only the configured API receives the summary',codex:'Responses API'})){
  await js(`document.querySelector('.ea-provider[data-id="${provider}"]').click();document.querySelector('.ea-help').click()`)
  await check(`(()=>{
    const d=document.querySelector('.ea-guide[open]'),body=d?.querySelector('section')
    return body&&body.innerText.includes('${needle}')&&body.innerText.includes('no automatic ECC permissions')
      &&body.innerText.includes('one running profile for 15 minutes')&&body.innerText.includes('ask before sending summary counts')
      &&body.clientHeight>0&&body.scrollWidth<=body.clientWidth+1
  })()`)
  await js("document.querySelector('.ea-guide>button').click()")
  await check("!!document.querySelector('.ea-settings')")
}
await js("document.querySelector('.ea-settings [name=model]').value='unsaved';document.querySelector('.ea-help').click();document.querySelector('.ea-guide[open]').close()")
await check("document.querySelector('.ea-settings [name=model]').value==='unsaved'")
console.log('PASS six AI setup guides, connection navigation and unsaved field retention')
await js(`document.querySelector('.ea-config').click()
window.aiMode=mode=>document.querySelector('.ea-modes [data-mode="'+mode+'"]').click()
window.aiAction=op=>document.querySelector('.ea-link [data-action="'+op+'"]').click()
aiMode('app');aiAction('PickApp')`)
await wait(180)
await check("document.querySelector('.ea-link strong').textContent==='codex preview.exe'")
await js("aiAction('LaunchApp')")
await wait(180)
await js("aiMode('web')")
await check("document.querySelector('.ea-link strong').textContent==='chatgpt.com/codex'&&!document.querySelector('.ea-link input')")
await js("aiAction('Website')")
await wait(180)
await js("aiMode('app');aiAction('UnlinkApp')")
await wait(180)
await check("!!document.querySelector('[data-action=PickApp]')&&!document.querySelector('[data-action=LaunchApp]')")
await js(`document.querySelector('.ea-provider[data-id=hermes]').click()
aiMode('web');document.querySelector('.ea-link input').value='http://127.0.0.1:4444';aiAction('SaveWebsite')`)
await wait(180)
await js("aiMode('api');document.querySelector('.ea-config').click()")
await check("!document.querySelector('.ea-settings [name=webUrl]')&&document.querySelector('.ea-settings [name=endpoint]').value==='http://127.0.0.1:8642'")
await js("document.querySelector('.ea-settings').requestSubmit()")
await wait(180)
await js("aiMode('web')")
await check("document.querySelector('.ea-link input').value==='http://127.0.0.1:4444'")
console.log('PASS independent installed app, official website, local web URL and API settings in preview')
await reset()
await js(`window.captionCalls=[]
window.captionHost=Object.assign(new EventTarget(),{postMessage:m=>captionCalls.push(m)})
attachShellCaption(document.querySelector('header'),document.querySelector('.preview-mode'),captionHost)
window.captionState=maximized=>captionHost.dispatchEvent(new MessageEvent('message',{data:{type:'desktop.frame',maximized}}))
captionState(false)`)
for(const width of [820,1024,1280,1920]){
  await size(width,720)
  await check(`[...document.querySelectorAll('.shell-actions button')].filter(b=>{
    const r=b.getBoundingClientRect()
    return r.width>20&&r.right<=innerWidth&&r.bottom<=document.querySelector('header').getBoundingClientRect().bottom&&r.left>=document.querySelector('#metrics').getBoundingClientRect().right
  }).length===3`)
}
await check(`(()=>{const buttons=document.querySelectorAll('.shell-actions button')
buttons.forEach(b=>b.click());captionState(true)
return buttons[1].dataset.tip==='Restore ECC'&&captionCalls.join()==='frame.state,frame.minimize,frame.toggle,frame.close'})()`)
await wait(200)
await js("document.querySelectorAll('.shell-actions button')[1].dispatchEvent(new PointerEvent('pointerover',{bubbles:true}))")
await wait(420)
await check("!document.querySelector('[title]')&&document.querySelector('#ecc-hint:popover-open').textContent==='Restore ECC'&&document.querySelector('#ecc-hint').getBoundingClientRect().right<=innerWidth")
await js("document.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape'}))")
await check("!document.querySelector('#ecc-hint')")
console.log('PASS integrated window controls, host requests and restore state')
await reset()
await size(1920,1080)
await js("switchDesktop(profiles[0]);bringTool('Server Control');window.testPanel=document.querySelector('#control')")
await wait(320)
for(const edge of ['n','s','e','w','ne','nw','se','sw']){
  const {x,y}=await js(`(()=>{
    const w=testPanel
    Object.assign(w.style,{left:'130px',top:'90px',width:'440px',height:'310px'})
    const h=w.querySelector('[data-edge=${edge}]'),r=h.getBoundingClientRect()
    const x=r.left+r.width/2,y=r.top+r.height/2
    if(document.elementFromPoint(x,y)!==h)throw Error('Blocked edge ${edge}: '+document.elementFromPoint(x,y)?.outerHTML.slice(0,120))
    return {x,y}
  })()`)
  const mouse=(type,px,py)=>call('Input.dispatchMouseEvent',{type,x:px,y:py,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1})
  await mouse('mousePressed',x,y)
  await mouse('mouseMoved',x+20,y+15)
  await mouse('mouseReleased',x+20,y+15)
  const actual=await js('[testPanel.offsetLeft,testPanel.offsetTop,testPanel.offsetWidth,testPanel.offsetHeight]')
  const left=edge.includes('w'),top=edge.includes('n')
  const expected=[left?150:130,top?105:90,left?420:edge.includes('e')?460:440,top?295:edge.includes('s')?325:310]
  if(String(actual)!==String(expected))throw Error(edge+' '+actual+' expected '+expected)
}
await check("String(eccLayout.get().windows['Server Control'].bounds)==='150,90,420,325'")
await js("testPanel.querySelector('.winhead button:nth-of-type(2)').click()")
await check("testPanel.querySelector('.resize-edge').offsetWidth===0")
await js("testPanel.querySelector('.winhead button:nth-of-type(2)').click()")
await check("testPanel.offsetWidth===420&&testPanel.offsetHeight===325")
console.log('PASS all eight Server Control resize edges, persisted bounds and maximize/restore')
await js(`switchDesktop(profiles.find(p=>p.id==='mc'));bringTool('Server Manager')
window.launchField=k=>document.querySelector('[data-name="Server Manager"] [data-key="'+k+'"]')
window.setLaunchField=(k,v)=>{const input=launchField(k);input.value=v;input.dispatchEvent(new Event('input'))}`)
for(const [file,mode,kind,locked] of [['game.jar','Manual','Direct launch',false],['vendor.BAT','Manual','Original batch',true],['vendor.BAT','Managed copy','Managed batch',false],['game.lnk','Manual','Shortcut',true]]){
  await js(`setLaunchField('launch','${mode}');setLaunchField('executable','${file}');setLaunchField('args','private-fixture')`)
  await check(`document.querySelector('.edcommand').textContent.startsWith('${kind}')&&!document.querySelector('.edcommand').textContent.includes('private-fixture')&&launchField('ram').disabled===${locked}`)
}
console.log('PASS direct, original BAT, managed BAT and shortcut source labels, heap controls and private preview')
await reset()
await js(`((nativeProfiles)=>{${fs.readFileSync(path.join(__dirname,'Web/editors.js'),'utf8')}})(true)`)
await js(`const verifyFixture=profiles.find(p=>p.id==='hy')
verifyFixture.setup={revision:'fixture',executable:'server.jar',protocol:'RCON'}
verifyFixture.editor=null
switchDesktop(verifyFixture)
window.profileMaintenance=async()=>({severity:'blocked',status:'attention',discovery:{java:'C:/test/java.exe'},findings:['blocked','optional','pending','mismatch','untested','ready'].map((severity,i)=>({severity,message:'test '+i,action:['java','credentials','config','import','connections','verify'][i]}))})
bringTool('Server Manager')
const verifyPage=()=>document.querySelector('[data-action="page:Verify"]').click()
verifyPage()
document.querySelector('[data-action="check:offline"]').click()`)
await wait(100)
await check("document.querySelectorAll('.ecc-finding').length===6")
await js("document.querySelector('.ecc-finding[data-severity=mismatch] button').click()")
await check("document.activeElement.dataset.action==='credentials:rescan'")
await js("verifyPage();document.querySelector('.ecc-finding[data-severity=blocked] button').click()")
await check("document.activeElement.dataset.key==='DesktopJavaPath'&&!document.activeElement.value")
await js("document.querySelector('button.edwide').click()")
await check("document.activeElement.value==='C:/test/java.exe'&&!verifyFixture.setup.DesktopJavaPath")
console.log('PASS verification states, credential review and opt-in Java draft without saving')
await reset()
await size(1240,680)
await checkPalettes()
await js(`(()=>{
  const theme=document.querySelector('[name=Theme]')
  theme.value='Forest';theme.dispatchEvent(new Event('input'))
  document.querySelector('.gs-save').click()
})()`)
await wait(200)
for(const [key,px] of [['small',40],['medium',56],['large',74]]){
  await js("eccSettings.mount(settingsPage)")
  await js(`(()=>{
    document.querySelector('[data-page=appearance]').click()
    const size=document.querySelector('#personalize [aria-label="Icon size"]')
    size.value='${key}';size.dispatchEvent(new Event('change'))
    document.querySelector('.personal-head button').click()
  })()`)
  const sized=`getComputedStyle(document.querySelector('#shortcuts button span')).width==='${px}px'`
  for(let i=0;i<20&&!await js(sized);i++)await wait(50)
  await check(sized)
}
await reset()
await js('switchDesktop(profiles[0])')
await wait(150)
await check("eccPreferences.Theme==='Forest'&&getComputedStyle(document.querySelector('#shortcuts button span')).width==='74px'")
console.log('PASS seven shared and ten legacy themes, discard, save, three shortcut sizes and reload')
await js('localStorage.clear()')
await size(1920,1080)
await reset()
const smoke=await js('window.eccSmoke()')
if(!smoke.passed)throw Error(JSON.stringify(smoke))
await reset()
await js("settingsNav.click()")
await wait(200)
await check(`(()=>{const page=id=>document.querySelector('.gs-menu [data-page="'+id+'"]').click()
  page('servers')
  if(!document.querySelector('[name=DesktopProcessPriority]')||document.querySelector('[name=AutoSaveIntervalMinutes],[name=ScheduledRestartHours]'))return false
  page('automation')
  return ['AutoSaveIntervalMinutes','ScheduledRestartHours','AutoSaveEnabled','ScheduledRestartEnabled'].every(k=>document.querySelectorAll('[name="'+k+'"]').length===1)
})()`)
await reset()
await js(`showDiscord()
const pickChannel=i=>{discordPicker.selectedIndex=i;discordPicker.dispatchEvent(new Event('change'))}
message.value='first channel draft';message.dispatchEvent(new Event('input'))
pickChannel(1)`)
await check("!document.querySelector('.edc-thread')&&document.querySelector('.edc-overview')&&message.value===''")
await check("document.querySelectorAll('.edc-overview .edc-card').length===3&&!document.querySelector('.edc-overview').textContent.includes('Open Live Logs')")
await js("message.value='two lines\\nretained';message.dispatchEvent(new Event('input'));discordEmbed.click()")
await check("document.querySelector('.edc-dialog[open]').textContent.includes('server-alerts')")
await js("document.querySelector('.edc-dialog[open]').close();pickChannel(0)")
await check("message.value==='first channel draft'&&feed.textContent.includes('MinerFox')")
await js("applyDiscordLabels({channelNames:{[discordPicker.value]:'server-news'},webhookChannelId:discordPicker.value})")
await check("document.querySelector('#discordDelivery').options[0].textContent==='#server-news · Bot'")
await check("discordPicker.selectedOptions[0].textContent.includes('#server-news')&&document.querySelector('#discordDelivery').options[1].textContent.includes('#server-news')&&feed.textContent.includes('#server-news')&&message.value==='first channel draft'")
await js("pickChannel(1)")
await check("message.value==='two lines\\nretained'&&!feed.textContent.includes('MinerFox')")
await js("composer.requestSubmit()")
await wait(200)
await check("!message.value&&feed.textContent.includes('retained')")
await js("document.querySelector('#collapse').click();window.openDiscordLogs()")
await check("!document.body.classList.contains('collapsed')&&document.activeElement===message")
console.log('PASS Discord overview, channel isolation, drafts, simulated send, embed destination and drawer restore')
await js(`document.querySelectorAll('.edc-tabs button')[1].click()
window.permissionOps=[]
const originalRequest=window.discordRequest
window.discordRequest=(op,data)=>{permissionOps.push(op);return originalRequest(op,data)}
document.querySelector('[name=commandsEnabled]').click()
document.querySelector('[name=allowedUsers]').value='100000000000000001'
document.querySelectorAll('[name=commandChannel]')[1].click()
document.querySelector('[data-write=permissions]').click()`)
await wait(250)
await check("discordState.connected&&discordState.settings.commandsEnabled&&discordState.settings.channels[1].commands&&discordState.settings.allowedUsers.length===1")
await js("document.querySelector('[name=commandsEnabled]').click();document.querySelector('[data-write=permissions]').click()")
await wait(250)
await check("discordState.connected&&!discordState.settings.commandsEnabled&&permissionOps.join()==='Save,Save'")
await js("document.querySelectorAll('.edc-tabs button')[3].click()")
await check(`(()=>{
  const panel=document.querySelector('.edc-settings')
  return discordState.connected&&panel.querySelector('[data-write=connection]').matches(':enabled')
    &&panel.innerText.includes('checks access before switching the connected bot')
    &&['token','webhook'].every(name=>{
      const input=panel.querySelector('[name='+name+']')
      return input.type==='password'&&input.value===''
    })&&permissionOps.join()==='Save,Save'
})()`)
console.log('PASS enable and disable Discord commands without disconnecting, connected bot settings show verification guidance and blank secret fields')
await js(`document.querySelectorAll('.edc-tabs button')[2].click()
window.beforeReplies=JSON.stringify(discordState.settings)
window.replyAction=label=>{
  const panel=document.querySelector('.edc-replies')
  const scope=label==='Add reply'?panel:[...panel.querySelectorAll('.rl-row')].find(row=>row.querySelector('strong').textContent==='test reply')
  const button=[...scope.querySelectorAll('button')].find(b=>b.textContent===label)
  button.click()
}
replyAction('Add reply')
const form=document.querySelector('.edc-dialog[open] form')
form.elements.trigger.value='test reply'
form.elements.response.value='hello'
form.querySelector('[type=submit]').click()`)
await wait(250)
await check("discordState.connected&&discordState.settings.replies.at(-1).trigger==='test reply'")
await js(`replyAction('Edit')
const edit=document.querySelector('.edc-dialog[open] form')
edit.elements.response.value='updated'
edit.elements.enabled.click()
edit.querySelector('[type=submit]').click()`)
await wait(250)
await check("discordState.connected&&discordState.settings.replies.at(-1).response==='updated'&&!discordState.settings.replies.at(-1).enabled")
await js("replyAction('Remove');document.querySelector('.edc-dialog[open] [type=submit]').click()")
await wait(250)
await check("discordState.connected&&JSON.stringify(discordState.settings)===beforeReplies&&permissionOps.join()==='Save,Save,Save,Save,Save'")
console.log('PASS connected Discord reply creation, editing, disabling and removal without changing other settings')
await js("document.querySelectorAll('.edc-tabs button')[0].click();document.querySelector('.edc-overview .edc-guide-open').click()")
await check("document.querySelector('.edc-setup[open] select').options.length===6&&document.querySelector('.edc-setup[open] a').href==='https://discord.com/developers/applications'")
for(const phrase of ['New Application','Message Content Intent','Guild Install','Copy Channel ID','Save settings','Hello from ECC']){
  await check("document.querySelector('.edc-setup[open] section').textContent.includes("+JSON.stringify(phrase)+")")
  await js("document.querySelector('.edc-setup[open] > .edc-line:last-child .primary').click()")
}
await check("!document.querySelector('.edc-setup[open]')&&permissionOps.length===5")
await js("document.querySelector('.edc-connection').click()")
await wait(250)
await js(`document.querySelectorAll('.edc-tabs button')[3].click()
document.querySelector('.edc-settings [name=token]').value='dummy'
document.querySelector('.edc-settings .edc-guide-open').click()
const guideStepPicker=document.querySelector('.edc-setup[open] select')
guideStepPicker.selectedIndex=3
guideStepPicker.dispatchEvent(new Event('change'))
Array.from(document.querySelectorAll('.edc-setup[open] button')).find(b=>b.textContent.includes('Go to Primary')).click()`)
await check("document.activeElement.name==='channelId'&&document.querySelector('.edc-settings [name=token]').value==='dummy'")
console.log('PASS Discord setup walkthrough and draft-preserving field navigation')
await js(`window.chrome.webview=new EventTarget()
const nativeStrip=document.querySelector('#metrics')
const cloned=nativeStrip.cloneNode(true)
nativeStrip.replaceWith(cloned)
document.querySelector('.metric-detail').remove()
connectPerformanceHeader(cloned,metricDetails(cloned))
window.emitHost=(cpu)=>chrome.webview.dispatchEvent(new MessageEvent('message',{data:{type:'performance.sample',time:Date.now(),host:{cpu,ram:5,ramTotal:10,disks:[],gpu:42,gpuName:'Fixture',cpuTemp:48,networkIn:1,networkOut:2},ai:{}}}))
series.forEach(s=>s.length=0)
outboundSeries.length=0
emitHost(21)`)
await check("series[3][0].value===1&&outboundSeries[0].value===2")
for(const width of [1920,1280,1024]){
  await size(width,850);await wait(100)
  await check(`(()=>{const card=document.querySelector('.network-meter'),[a,b]=card.querySelectorAll('span'),plot=card.querySelector('.plot')
  return a.textContent.includes('1.0')&&b.textContent.includes('2.0')&&a.scrollWidth<=a.clientWidth&&b.getBoundingClientRect().bottom<=plot.getBoundingClientRect().top&&plot.querySelectorAll('[data-lane]').length===2})()`)
}
await size(1920,1080)
const move=async index=>{
  const pos=await js(`(()=>{const r=document.querySelectorAll('#metrics .metric')[${index}].getBoundingClientRect();return {x:r.left+r.width/2,y:r.top+12}})()`)
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...pos})
  await wait(185)
}
await move(0)
await check("document.querySelector('.metric-detail.visible').textContent.includes('21.0%')")
await js("window.originalCard=document.querySelector('.metric-detail.visible')")
for(let n=22;n<=25;n++){
  await wait(500);await js('emitHost('+n+')')
  await check("originalCard===document.querySelector('.metric-detail.visible')&&originalCard.textContent.includes('"+n+".0%')")
}
for(let i=1;i<7;i++){
  await move(i)
  await check("(()=>{const r=originalCard.getBoundingClientRect();return originalCard.classList.contains('visible')&&r.left>=0&&r.right<=innerWidth+1&&r.bottom<=innerHeight+1})()")
}
await js("window.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape'}))")
await check("!document.querySelector('.metric-detail.visible')")
if(errors.length)throw Error(errors.join())
console.log('PASS seven metric cards, continuous pointer hover across four 500 ms readings, viewport bounds and Escape')
await call('Browser.close').catch(()=>{});ws.close()
}
main().catch(e=>{console.error(e);child.kill();process.exitCode=1}).finally(async()=>{
  if(child.exitCode===null)await Promise.race([new Promise(resolve=>child.once('exit',resolve)),wait(2000)])
  if(child.exitCode!==null)fs.rmSync(tmp,{recursive:true,force:true,maxRetries:4,retryDelay:100})
})
