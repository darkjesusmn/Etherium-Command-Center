'use strict'
// Exercise the actual guard functions with local, in-memory profiles only.
const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict')
// Repeated worker snapshots must never open a browser per refresh.
{
  const opened=[],dialogs=[]
  const ctx={serverLocked:p=>p.unknown,window:{openDeviceLink:url=>opened.push(url)},
    serverLogin:p=>{dialogs.push(p.pid);p.updateLogin=()=>{}}}
  vm.runInNewContext(part('desktop','function currentServerDevice(','function serverLogin('),ctx)
  const base='https://oauth.accounts.hytale.com/oauth2/device/verify?user_code='
  const p={pid:42,started:1,online:true,login:{state:'Pending'},device:{url:base+'TEST-1234',code:'TEST-1234'}}
  for(const url of ['https://example.org/',base+'TEST-0000',base+'TEST-1234&redirect=bad']){
    ctx.syncServerLogin({...p,device:{...p.device,url}})
  }
  ctx.syncServerLogin({...p,device:{...p.device,expires:1}})
  assert.equal(opened.length,0)
  for(let i=0;i<30;i++)ctx.syncServerLogin(p)
  assert.deepEqual(opened,[p.device.url])
  assert.deepEqual(dialogs,[42])
  p.device={url:base+'TEST-5678',code:'TEST-5678'}
  ctx.syncServerLogin(p)
  assert.equal(opened.length,2)
  p.login={state:'Succeeded',joinable:true}
  ctx.syncServerLogin(p)
  assert.equal(p.openedDevice,undefined)
  assert.equal(ctx.currentServerDevice(p),null)
}
function part(file,start,end){
  const source=fs.readFileSync(__dirname+'/Web/'+file+'.js','utf8')
  const i=source.indexOf(start),j=source.indexOf(end,i)
  assert(i>=0&&j>i)
  return source.slice(i,j)
}
async function joinGuard(){
  const listeners=new Set(),logs=[],sent=[]
  const bridge={
    addEventListener(_,fn){listeners.add(fn)},removeEventListener(_,fn){listeners.delete(fn)},
    postMessage(packet){sent.push(packet)}
  }
  let expire
  const ui={nativeProfiles:true,performance,window:{chrome:{webview:bridge},eccDiagnostic:(...args)=>logs.push(args)},
    setTimeout(fn){expire=fn},clearTimeout(){},document:{createElement(){return {append(){}}}}}
  vm.runInNewContext(part('wizard','let nextRequest=0','if(nativeProfiles){')+
    part('wizard','if(nativeProfiles)window.profileMaintenance=','if(nativeProfiles)window.updateStoredProfile=')+
    part('desktop','async function refreshJoinInfo(','function display()'),ui)
  const output={replaceChildren(){this.textContent=''},append(node){this.textContent+=node.textContent||''}}
  const button={setAttribute(){}}
  const panel={querySelector:()=>({querySelector:key=>key==='button'?button:output})}
  const p={id:'spt',prefix:'SPT',setup:{revision:'a'}}
  const send=(requestId,revision)=>listeners.forEach(fn=>fn({data:{requestId,profile:{prefix:'SPT',revision},
    detail:{addresses:[],port:12345,source:'Fixture'}}}))
  const first=ui.refreshJoinInfo(p,panel)
  assert.equal(ui.window.eccChangesPending(),false)
  assert(button.disabled)
  expire()
  await first
  assert.equal(button.textContent,'Retry')
  assert.match(output.textContent,/SPT.*timed out/)
  assert(logs.some(([level,area])=>level==='ERROR'&&area==='Profiles · Join for [SPT] · request 1'))
  const retry=button.onclick()
  send(1,'a')
  assert(button.disabled)
  p.setup.revision='b'
  send(2,'a')
  await retry
  assert.match(output.textContent,/Profile changed/)
  const last=button.onclick()
  send(3,'b')
  await last
  assert.match(output.textContent,/Fixture/)
  assert.equal(sent.length,3)
  assert(!button.disabled&&!listeners.size)
  console.log('PASS SPT Join read timeout, request ID, stale reply, changed revision, retry and cleanup')
}
async function test(){
  await joinGuard()
  let input,answer='cancel',blocked=0,closed=0
  const p={prefix:'FIX',id:'custom',setup:{revision:'one'},windows:[],editor:{drafts:{'Profile Editor':{port:42}}},tools:{}}
  const rows=[{id:p.id,prefix:p.prefix,revision:'one',profile:'Fixture'}]
  const ctx={window:{eccChangesPending:()=>false,eccDiagnostic(){},initializePreviewEditor(){}},
    sim:p,profiles:[p],performance,serverBatch:0,refreshing:false,defaults:new Map(),pendingChanges:new Set(),
    nativeProfiles:true,request:async()=>({profiles:rows,defaults:[]}),storedSettings:r=>r,serverLocked:()=>false,
    display(){},pollServers(){},showProfileIssues(){},desk:{querySelectorAll:()=>[]},destinations:new Map(),
    document:{addEventListener(_,fn){input=fn}},choice(){},cancel:{},log(){},error(){blocked++},ask:async()=>answer}
  ctx.launchCatalogs=new Map()
  vm.runInNewContext(part('wizard','function cacheDefaults(','window.launchReference=')+part('lifetime','let generation=','const dialogOpen=')+'\n'+part('wizard','window.eccRefreshCommands=','async function refreshLibrary'),ctx)
  let minimized=0
  const w={dataset:{},isConnected:true,querySelector(selector){
    assert.equal(selector,'[data-tip="Minimize"]')
    return {click(){minimized++}}
  }},close=()=>ctx.window.eccReviewClose(w,p,'Profile Editor',()=>closed++)
  await close();assert.equal(closed,0)
  answer='discard'
  const waiting=close();input();await waiting;assert.equal(closed,0);assert.equal(blocked,1)
  p.editor.saving=true;await close();assert.equal(blocked,1);assert.equal(minimized,1);p.editor.saving=false
  answer='keep';await close();assert.equal(closed,1);assert.equal(p.editor.drafts['Profile Editor'].port,42)
  const refresh=ctx.window.eccRefreshCommands
  rows[0].revision='two';await assert.rejects(refresh(),/resolve open tools/)
  assert.equal(p.setup.revision,'one')
  rows[0].revision='one'
  const cmd=p.tools['Server Commands']={selected:'old',entries:[1],draft:'pending'}
  await assert.rejects(refresh(),/pending command/)
  cmd.draft=''
  await refresh();assert.equal(cmd.selected,null);assert.equal(cmd.entries.length,0)
  assert.equal(p.editor.drafts['Profile Editor'].port,42)
  answer='discard';await close();assert.equal(closed,2);assert(!p.editor.drafts['Profile Editor'])
  rows[0].revision='two';p.online=true;await assert.rejects(refresh(),/Stop it/)
  p.online=false
  const race=refresh();input();await assert.rejects(race,/drafts changed/)
  p.nav={dataset:{}};await refresh();assert.equal(p.setup.revision,'two')
  rows.length=0;await assert.rejects(refresh(),/removed/)
  console.log('PASS draft retention, discard, changed approval, save guard, catalog reset, profile changes, stale and missing targets')
}
test().catch(e=>{console.error(e);process.exitCode=1})
