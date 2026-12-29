'use strict'
// Local bridge and document doubles. No package access or desktop restart.
const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict')
function part(file,start,end){
  const code=fs.readFileSync(__dirname+'/Web/'+file+'.js','utf8')
  const a=code.indexOf(start),b=code.indexOf(end,a)
  assert(a>=0&&b>a)
  return code.slice(a,b)
}
const profile={},nodes=[],calls=[],window={eccProfilesLoaded:true,eccOperations:{idleForUpdate:()=>true}}
const status={ready:true,staged:true,version:'2',offlineVersion:'3',rollbackAvailable:true,rollbackVersion:'1',
  transactions:[{timestamp:'2026-01-01',actor:'operator',version:'1',message:'Applied',outcome:'Committed',elapsedMs:123}]}
function node(parent,tag,cls,textContent){
  const obj={textContent,dataset:{},classList:{add(){}},isConnected:true,setAttribute(){},removeAttribute(){},append(){}}
  nodes.push(obj)
  return obj
}
const ctx={window,performance,queueMicrotask,clearTimeout,setTimeout:()=>0,root:{},current:'updates',
  profiles:[profile],paused:false,serverLost:false,serverStatusError:'',w:{},document:{querySelector:()=>null},
  serverLocked:p=>p.unknown,headerStatusFresh:()=>true,refreshing:false,serverBatch:false,message:{value:''},drafts:new Map(),
  nativeProfiles:true,installedVersion:'1',card:node,node,action:(parent,text,icon,onclick)=>Object.assign(node(parent,'button','',text),{onclick}),
  updateDisplayText:(n,text)=>n.textContent=text}
window.diagnosticsRequest=async(op,input)=>{
  if(op==='UpdateStatus')return status
  calls.push([op,input.source,input.version])
  return {message:'Accepted'}
}
vm.runInNewContext(part('wizard','let nextRequest=0','if(nativeProfiles){')+
  part('wizard','function reloadBlocker(','async function changeLibrary(')+
  part('settings','function releaseCheck()','function browserAccess()')+'releaseCheck()',ctx)
const flush=()=>new Promise(resolve=>setImmediate(resolve))
async function testRecordingFeed(){
  const rows=[],latest={},feed={scrollTop:0,addEventListener(_,callback){this.scroll=callback},
    setAttribute(key,value){this[key]=value},focus(){ctx.document.activeElement=this}}
  const events=['DEBUG','ERROR','CONTEXT','PERF'].map((level,i)=>({level,id:i+1,time:1700000000000,
    detail:'Worker',area:'Settings for [TEST] · request 42',ms:i===3?12:null}))
  const ctx={feed,queuedRows:rows,nativeProfiles:true,profiles:[],schedulePendingLogs(){},$:id=>id==='#latestLog'?latest:id==='#copy'?ctx.logCopy:id==='#logFollow'?ctx.logFollow:{},
    channel:'Program',filteredDiscord:()=>false,logLines:{get childElementCount(){return rows.length},dataset:{}},
    document:{activeElement:latest},logFollow:{},logCopy:{dataset:{}},updateDisplayText:(el,value)=>el.textContent=value,
    recStatus:{dataset:{}},recordingSummary(){return 'Active'},paintHealth(){},window:{
      diagnosticsRequest:async(_,input)=>({recording:{enabled:true},events:events.slice(input.after)})}}
  vm.runInNewContext('let checking=false,after=0,latestWriter,latestRecording;'+
    part('desktop','let reviewingLogs=false','function appendVisible(')+
    part('desktop','function appendServerLogs(','function schedulePendingLogs(')+
    part('settings','async function health()','if(!lan&&window.diagnosticsRequest){'),ctx)
  await ctx.health()
  await ctx.health()
  assert.deepEqual(rows.map(r=>r.level),events.map(e=>e.level))
  assert(rows.every(r=>r.source==='Program'&&r.text.includes('request 42')))
  assert.match(rows.at(-1).text,/12 ms/)
  feed.scrollTop=-100
  feed.scroll()
  ctx.logArrival(rows.length)
  assert.match(latest.textContent,/4 new/)
  assert.equal(feed.scrollTop,-100)
  assert.equal(ctx.logFollow.textContent,'Reading earlier')
  latest.onclick()
  assert.equal(ctx.document.activeElement,feed)
  assert.equal(ctx.logFollow.textContent,'Following latest')
  assert(latest.hidden&&feed.scrollTop===0)
  console.log('PASS recording feed categories, units, cursor, review and jump to latest')
}
async function test(){
  await testRecordingFeed()
  await flush()
  let callback
  window.chrome={webview:{
    addEventListener:(name,fn)=>{callback=fn},removeEventListener(){},
    postMessage:({requestId,profile})=>{
      assert.equal(window.eccSafeToUpdate(),profile.op!=='Save')
      callback({data:{requestId}})
    }
  }}
  for(const op of ['InstallUpdate','RollbackUpdate','UpdateStatus','Save'])await ctx.request('settings.request',{op})
  window.eccSettings={hasDraft:()=>true}
  assert.equal(window.eccSafeToUpdate(),false)
  delete window.eccSettings
  ctx.paused=true
  assert.match(window.eccUpdateBlocker(),/resume or discard the paused setup/)
  assert.equal(window.eccSafeToUpdate(),false)
  ctx.paused=false
  assert.equal(window.eccSafeToUpdate(),true)
  const find=label=>nodes.find(n=>n.textContent?.startsWith(label))
  const install=find('Install download'),offline=find('Install offline'),rollback=find('Roll back')
  assert(nodes.some(n=>n.textContent?.includes('operator · 1 · Committed · Applied · 123 ms')))
  for(const key of ['online','players','recoveryDue','launcherPending','unknown']){
    profile[key]=1
    assert.equal(window.eccSafeToUpdate(),false)
    delete profile[key]
  }
  let warning
  window.eccPatch={ask:async options=>{warning=options.message;return 'cancel'}}
  await install.onclick()
  assert.match(warning,/finish REC, disconnect browsers/)
  assert.match(warning,/server PC to approve hardware monitoring/)
  assert(!warning.includes('browser access off'))
  window.eccPatch.ask=async()=>{profile.online=true;return 'yes'}
  await offline.onclick()
  assert.deepEqual(calls,[])
  profile.online=false
  window.eccPatch.ask=async()=> 'yes'
  for(const button of [install,offline,rollback]){
    await Promise.all([button.onclick(),button.onclick()])
    await flush()
  }
  assert.deepEqual(calls,[['InstallUpdate','download','2'],['InstallUpdate','offline','3'],['RollbackUpdate','rollback','1']])
  console.log('PASS local update history, idle gates, cancellation, race, duplicate clicks and version binding')
  await testBrowserUpdate()
  if(process.argv.includes('--browser'))await browserFixture()
}
async function testBrowserUpdate(){
  const approvals=[],sent=[],notes=[],timers=[]
  const lan={state:{role:'Owner',canHost:true},host:async(op,args)=>{
    if(op==='UpdateStatus')return status
    sent.push([op,args.version])
    throw Error('Network unavailable.')
  }}
  const list=[]
  function localNode(...args){
    const n=node(...args)
    n.remove=()=>{n.removed=true}
    n.querySelector=()=>({})
    list.push(n)
    return n
  }
  const context={...ctx,window:{eccLan:lan},node:localNode,card:localNode,
    action:(p,t,i,onclick)=>Object.assign(localNode(p,'button','',t),{onclick}),
    confirmHost:async(p,message)=>{approvals.push(message);return 'fixture'},
    setTimeout:(fn,ms)=>timers.push([fn,ms])}
  vm.runInNewContext(part('settings','function releaseCheck()','function browserAccess()')+'releaseCheck()',context)
  await flush()
  const install=list.find(n=>n.textContent?.startsWith('Install download'))
  assert.equal(list.filter(n=>n.removed).length,3)
  await Promise.all([install.onclick(),install.onclick()])
  assert.deepEqual(sent,[['InstallUpdate','2']])
  assert.equal(approvals.length,1)
  assert.match(approvals[0],/local approval of hardware monitoring/)
  assert.match(approvals[0],/Sign back in and verify/)
  assert(list.some(n=>n.textContent?.includes('Installation unconfirmed')))
  let next={status:503,headers:{get:name=>name==='X-ECC-Restart'?'update':null}}
  const remote={performance,AbortSignal,clearTimeout,setTimeout:()=>0,fetch:async()=>next,lan,
    document:{hidden:false},trace(){},note:message=>notes.push(message),snapshot(){},expired:false,goodUntil:0,flight:null,refresh:null}
  vm.runInNewContext(part('remote','async function post(','if(!desktopSession){')+
    part('remote','let awaitingUpdate=false','let actionSequence=0'),remote)
  await remote.poll()
  assert.match(notes.at(-1),/reopen Browser access/)
  next={status:503}
  await remote.poll()
  assert.match(notes.at(-1),/Reconnecting/)
  next={status:200,ok:true,json:async()=>({ok:true})}
  await remote.poll()
  assert.match(notes.at(-1),/Check the installed version/)
  assert(!notes.join(' ').includes('Update complete'))
  console.log('PASS LAN approval, single request, disconnect uncertainty, sealed status and reconnect guidance')
}
async function browserFixture(){
  const browser=await require('playwright').chromium.launch({channel:'msedge',headless:true})
  try{
    const page=await browser.newPage()
    const errors=[]
    page.on('pageerror',e=>errors.push(e.message))
    await page.setContent('<main></main>')
    await page.addStyleTag({path:__dirname+'/Web/operations.css'})
    await page.addScriptTag({path:__dirname+'/Web/operations.js'})
    const frames=await page.evaluate(async data=>{
      window.ico=()=>'';window.serverLost=false
      window.operationRequest=async()=>({history:[],schedules:[]})
      window.diagnosticsRequest=async()=>({...data,transactions:Array(50).fill(data.transactions[0])})
      await window.eccOperations.mount(document.querySelector('main'),[])
      const frame=()=>new Promise(resolve=>requestAnimationFrame(resolve))
      const times=[]
      for(let i=0;i<12;i++){
        const before=await frame()
        document.querySelectorAll('.eo-tabs button')[i%2?0:2].click()
        times.push(await frame()-before)
      }
      document.querySelectorAll('.eo-tabs button')[2].click()
      return times
    },status)
    assert.deepEqual(errors,[])
    assert.equal(await page.locator('tbody tr').count(),50)
    assert.match(await page.locator('tbody tr').first().innerText(),/ECC desktop.*operator/s)
    await page.evaluate(()=>{
      const session={enabled:true,sessionId:'fixture',outcome:'Active',history:[]}
      for(let i=0;i<3;i++)window.eccOperations.recording(session,r=>r.outcome)
    })
    assert.equal(await page.locator('.eo-recording:visible').count(),1)
    assert.match(await page.locator('.eo-recording').innerText(),/Active/)
    await page.evaluate(()=>{
      const history=[{sessionId:'fixture',outcome:'Stopped',endedUtc:new Date().toISOString()}]
      for(let i=0;i<3;i++)window.eccOperations.recording({enabled:false,state:'Off',history},r=>r.outcome)
    })
    assert.equal(await page.locator('.eo-recording:visible').count(),0)
    assert.equal(await page.locator('tbody tr').filter({hasText:'Diagnostic Recording'}).count(),1)
    console.log('PASS Edge fixture, 50 update rows. Tab switch frame intervals (ms)',frames.map(v=>v.toFixed(1)).join(', '))
    await page.addStyleTag({path:__dirname+'/Web/settings.css'})
    await page.addScriptTag({content:`
      const nativeProfiles=true,installedVersion='1',root=document.body,current='updates'
      function card(){return node(root,'section')}
      function updateDisplayText(n,value){if(n.textContent!==value)n.textContent=value}
      ${part('settings','const node=(','function notice(')}
      ${part('settings','function releaseCheck()','function browserAccess()')}
    `})
    const result=await page.evaluate(async data=>{
      let polls=0,progress=0
      window.diagnosticsRequest=async()=>({...data,busy:true,ready:true,channel:'Stable',message:'Verifying '+(++polls)})
      releaseCheck()
      const timer=setInterval(()=>eccOperations.progress({id:'check',kind:'Checking '+(++progress),update:true}),100)
      const frame=()=>new Promise(resolve=>requestAnimationFrame(resolve))
      await new Promise(resolve=>setTimeout(resolve,1500))
      const times=[],start=await frame(),initialPolls=polls,initialProgress=progress
      let last=start
      while(last-start<10000){
        const next=await frame()
        times.push(next-last)
        last=next
      }
      clearInterval(timer)
      eccOperations.progress(null)
      times.sort((a,b)=>a-b)
      return {duration:last-start,frames:times.length,polls:polls-initialPolls,progress:progress-initialProgress,
        median:times[Math.floor(times.length*.5)],p95:times[Math.floor(times.length*.95)],max:times.at(-1),
        over50:times.filter(t=>t>50).length,idle:eccOperations.idleForUpdate()}
    },status)
    assert.deepEqual(errors,[])
    assert(result.polls>=15&&result.progress>=75&&result.idle)
    console.log('PASS warmed Edge fixture (ms)',JSON.stringify(result))
  }finally{await browser.close()}
}
test().catch(error=>{console.error(error);process.exitCode=1})
