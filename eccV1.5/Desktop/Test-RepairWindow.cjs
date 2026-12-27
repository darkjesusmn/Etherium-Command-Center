const fs=require('fs'),path=require('path'),os=require('os'),{spawn}=require('child_process'),{pathToFileURL}=require('url')
const wait=ms=>new Promise(r=>setTimeout(r,ms)),tmp=fs.mkdtempSync(path.join(os.tmpdir(),'ecc5b-'))
const chrome=process.env.ECC_TEST_CHROME||path.join(process.env.ProgramFiles,'Google','Chrome','Application','chrome.exe')
const child=spawn(chrome,['--headless=new','--disable-background-networking','--no-first-run','--disable-sync','--no-default-browser-check','--remote-debugging-port=0','--user-data-dir='+tmp,'about:blank'],{windowsHide:true,stdio:'ignore'})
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
await size(1100,800)
const check=async expr=>{if(!await js(expr))throw Error(expr)}
const web=file=>fs.readFileSync(path.join(__dirname,'Web',file),'utf8')
if(process.argv.includes('--mirror')){
  await js('document.body.innerHTML='+JSON.stringify(web('remote.html').split('<body>')[1].split('</body>')[0]))
  await js('document.head.appendChild(document.createElement("style")).textContent='+JSON.stringify(web('remote.css')))
  await js(`window.sent=[];window.fetch=async (url,opt)=>{
    if(url==='/frame')return new Response(await new Promise(r=>document.createElement('canvas').toBlob(r,'image/jpeg')))
    if(url==='/input')sent.push(JSON.parse(opt.body))
    return Response.json({ok:true,servers:[],logs:[],metrics:{}})
  }`)
  await js(web('remote.js').replace('location.protocol',"'https:'"))
  await js("document.querySelector('#secret').value='fixture';document.querySelector('#login').requestSubmit()")
  await wait(600)
  await check("!document.querySelector('#dashboard').hidden && !document.querySelector('#mirror-state').textContent")
  await js("const area=document.querySelector('#mirror-stage');area.dispatchEvent(new KeyboardEvent('keydown',{key:'a',code:'KeyA'}));area.dispatchEvent(new KeyboardEvent('keyup',{key:'a',code:'KeyA'}))")
  await wait(100)
  await check("sent.map(x=>x.kind).join(',')==='keydown,keyup'")
  await js("document.querySelector('#mirror-fallback').click()")
  await check("area.hidden && document.querySelector('#metrics').clientWidth>0")
  await js("document.querySelector('#leave').click()")
  await check("document.querySelector('#dashboard').hidden && document.querySelector('canvas').width===0")
  if(errors.length)throw Error(errors.join())
  console.log('PASS Chrome mirror fixture, input order, overview and disconnect')
  await call('Browser.close').catch(()=>{});ws.close();return
}
await call('Page.navigate',{url:pathToFileURL(path.join(__dirname,'Web','index.html')).href+'#mc'})
await wait(900)
if(errors.length)throw Error(errors.join())
if(process.argv.includes('--spt')){
  await js(`(()=>{
    const nativeProfiles=true
    ${web('tools.js')}
    const p=window.sptFixture={id:'spt',prefix:'TEST',profile:'Test',checked:true,online:false,setup:{revision:'fixture'}}
    window.calls=[]
    const downloads=[],installed=[]
    window.toolRequest=async(_,p,{op,query,page,modId,versionId,folder,scope,previewToken,confirmClient})=>{
      calls.push(op)
      if(op==='History')return {result:{history:[]}}
      if(op==='Search'){
        window.lastSearch={query,page}
        return {result:{forge:{items:[{id:1,name:'Example',summary:'Server mod'}],more:page===1}}}
      }
      if(['Versions','Download','Install'].includes(op)&&String(modId)!=='1')throw Error('Wrong project')
      if(op==='Versions')return {result:{forge:{versions:[{id:2,version:'1.0',spt:'4.x'}]}}}
      if(['Download','Install'].includes(op)&&String(versionId)!=='2')throw Error('Wrong file')
      if(op==='Download')downloads.push({name:'Example',modId:1,versionId:2,version:'1.0',bytes:1000})
      if(op==='PreviewInstall')return {result:{inventory:{preview:{layout:'Mixed',clientRole:'Headless',
        serverTarget:'Server/example',clientTarget:'Headless/example.dll',serverFiles:2,clientFiles:1,token:'fixture'}}}}
      if(op==='Install'){
        if(previewToken!=='fixture'||!confirmClient)throw Error('Missing mixed preview confirmation')
        installed.push({folder:'Other folder',enabled:true,scope:'Headless',canToggle:true,target:'Headless/example.dll'})
      }
      if(['Enable','Disable'].includes(op)){
        if(folder!=='Other folder'||scope!=='Headless')throw Error('Wrong location')
        installed[0].enabled=op==='Enable'
      }
      return {result:{message:'OK',downloads,inventory:{installed}}}
    }
    window.panel=document.createElement('div');document.body.append(panel)
    window.pressMod=label=>{const b=[...panel.querySelectorAll('button')].find(b=>b.textContent.trim()===label);if(!b||b.disabled)throw Error(label+' '+panel.innerText);b.click()}
    renderGameTool(panel,'SPT Mods',p,()=>{})
  })()`)
  const press=async(...labels)=>{for(const label of labels){await wait(75);await js('pressMod('+JSON.stringify(label)+')')}}
  await press('Discover')
  await check("lastSearch.query==='' && lastSearch.page===1")
  await js("const q=panel.querySelector('[aria-label=\"Search SPT mods\"]');q.value='Example';q.dispatchEvent(new Event('input'))")
  await press('Search','Next')
  await check("lastSearch.query==='Example' && lastSearch.page===2")
  await press('Previous','Releases','Download','Updates','Check releases')
  await check("[...panel.querySelectorAll('button')].some(b=>b.disabled&&b.textContent.trim()==='Downloaded')")
  await press('Back','Downloads','Install')
  await check("panel.innerText.includes('Server/example')&&panel.innerText.includes('Headless/example.dll')&&!calls.includes('Install')")
  await press('Install including Headless','Disable','Disable','Enable','Enable')
  await check("calls.join(',')==='List,Search,Search,Search,Search,Versions,Download,History,Versions,History,PreviewInstall,Install,Disable,Enable'")
  await js("sptFixture.online=true;panel.refreshTool(sptFixture)")
  await check("[...panel.querySelectorAll('button')].some(b=>b.disabled&&b.textContent.trim()==='Disable')")
  await press('Downloads')
  await check("[...panel.querySelectorAll('button')].some(b=>b.disabled&&b.textContent.trim()==='Install')")
  if(errors.length)throw Error(errors.join())
  console.log('PASS SPT desktop workflow with simulated tool replies')
  await call('Browser.close').catch(()=>{});ws.close();return
}
if(process.argv.includes('--apps')){
  for(const id of ['mc','pz','hy','pw','vh','sf','spt','dz']){
    await js("switchDesktop(profiles.find(p=>p.id==='"+id+"'))")
    await check("control.querySelector('.joinInfo').textContent.includes('192.0.2.10:') && control.querySelector('.joinInfo').textContent.includes('Join password')")
    const names=['Server Commands','Connection Checks']
    if(['mc','pz','hy'].includes(id))names.push('Item Spawner')
    if(id==='pz')names.push('Vehicle Spawner','Modded Spawner')
    if(id==='hy')names.push('Hytale Manager','Hytale Mods')
    if(id==='spt')names.push('SPT Mods')
    for(const name of names){
      await check("shortcuts['"+name+"'].querySelector('svg path').getAttribute('d').length>5")
      await js("shortcuts['"+name+"'].click()")
      if(errors.length)throw Error(errors.join())
      await check("![...desk.querySelectorAll('.gt-tabs button')].some(b=>['Items','Vehicles','Modded','Checks','Mods'].includes(b.textContent.trim()))")
      await check("[...desk.querySelectorAll('.window')].some(w=>w.dataset.name==='"+name+"'&&!w.hidden&&w.querySelector('.gt')?.innerText.length>5)")
    }
    await check("desk.querySelectorAll('.window:not([hidden])').length>="+names.length)
  }
  if(errors.length)throw Error(errors.join())
  console.log('PASS standalone app shortcuts and windows on eight game desktops')
  await call('Browser.close').catch(()=>{});ws.close();return
}
await js("switchDesktop(profiles.find(p=>p.id==='mc'));showLogs(sim.name);for(let i=0;i<180;i++)record('Test row '+i,'CHAT',sim.name);openTool('Log Explorer')")
await wait(300)
await check("feed.scrollTop===0 && feed.scrollHeight>feed.clientHeight")
await js("new Promise((resolve,reject)=>{const t=setTimeout(()=>reject(Error('Log review scroll timeout')),3000);feed.addEventListener('scroll',()=>{clearTimeout(t);resolve()},{once:true});feed.scrollTop=-160})")
await check("reviewingLogs")
await js("record('Test unread row','WARN',sim.name)")
await wait(240)
await check("!latestLog.hidden && unreadLogs>=1 && feed.scrollTop<-100")
await js("latestLog.click();document.querySelector('.lxTabs [data-category=Warnings]').click()")
await wait(160)
await js("for(let i=0;i<80;i++)record('Following '+i,'INFO',sim.name)")
await wait(150)
await check("feed.scrollTop===0&&feed.lastElementChild.lastElementChild.lastElementChild.textContent.includes('Following 79')")
await check("feed.scrollTop===0&&latestLog.hidden&&document.querySelector('.results').innerText.includes('Test unread row')&&!document.querySelector('.results').innerText.includes('Test row 80')")
await js("openTool('Log Explorer');openTool('Performance');const testNow=Date.now();for(let i=0;i<=7200;i++)eccPerformance.sample({time:testNow-(7200-i)*500,servers:[{prefix:sim.prefix,online:true,started:testNow-4000000,cpu:i===1?98:15,players:0,read:2,write:1,ram:5,owned:2,pid:123}]})")
await wait(400)
await check("document.querySelectorAll('.serverMetrics canvas').length>=6 && document.querySelector('.serverMetrics').innerText.includes('98%')")
await js("document.querySelector('.serverMetrics .pf-bar button').click()")
await wait(200)
await check("!document.querySelector('.serverMetrics').innerText.includes('98%')")
await js("const testP={id:'hy',online:true,checked:true,pid:12,started:23,login:{state:'Pending'},device:{url:'https://oauth.accounts.hytale.com/oauth2/device/verify',code:'FAKE-1234'}};window.openDeviceLink=()=>{};syncServerLogin(testP)")
await check("!!document.querySelector('.serverLogin[open]')")
await js("testP.login={state:'Succeeded',joinable:true};syncServerLogin(testP)")
await check("!document.querySelector('.serverLogin[open]')")
if(errors.length)throw Error(errors.join())
console.log('PASS live log review and follow, explorer filters, one-hour performance and Hytale confirmation')

await call('Browser.close').catch(()=>{});ws.close()
}
main().catch(e=>{console.error(e);child.kill();process.exitCode=1}).finally(async()=>{
  if(child.exitCode===null)await Promise.race([new Promise(resolve=>child.once('exit',resolve)),wait(2000)])
  if(child.exitCode!==null)fs.rmSync(tmp,{recursive:true,force:true,maxRetries:4,retryDelay:100})
})
