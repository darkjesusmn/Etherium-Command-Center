// No network or server launch. Exercise the actual desktop request adapter.
const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict')
const read=name=>fs.readFileSync(__dirname+'/Web/'+name+'.js','utf8')
const source=read('desktop')
const part=(a,b)=>source.slice(source.indexOf(a),source.indexOf(b,source.indexOf(a)))
{
  const queuedRows=[],logs=[]
  const receiveLogs=new Function('queuedRows','logs',`
    const byPrefix=new Map(['A','B'].map(prefix=>[prefix,{prefix,name:'Same game'}]))
    let previousLogs=new Map()
    return data=>{
      ${part('const received=new Map(),freshLines=[]','if(queuedRows.length)schedulePendingLogs()')}
    }`)(queuedRows,logs)
  const first={source:'Program',id:'notice-1',level:'ERROR',text:'Join lookup failed',stamp:1}
  const bucket={source:'MC',id:'game-1',level:'INFO',text:'Lines 1',stamp:2}
  receiveLogs({logs:[bucket,first]})
  receiveLogs({logs:[first,{...first,id:'notice-2',stamp:3},{...bucket,text:'Lines 2'}]})
  assert.deepEqual(queuedRows.map(l=>l.text),['Join lookup failed','Lines 2','Join lookup failed'])
  receiveLogs({logs:['A','B'].map(source=>({source,id:source,level:'INFO',text:'Saving game data.'}))})
  assert.deepEqual(queuedRows.slice(-2).map(l=>l.prefix),['A','B'])
}
const p={prefix:'MC',profile:'Test',name:'Minecraft',players:1,capacity:8,pid:123,started:Date.now()-1000,
  checked:true,observedAt:Date.now(),online:true,setup:{revision:'private-revision',directory:'private-path'}}
let receive,out,calls=[],modal=false
let authorized=true
const host={postMessage:m=>{
  if(m.op==='CheckWorkspace'){
    assert.equal(m.workspace,'test')
    receive({data:{type:'lan.settings',id:m.id,result:{allowed:authorized}}})
  }else out=structuredClone(m)
},addEventListener:(type,fn)=>{receive=fn}}
const context={host,performance,setTimeout,clearTimeout,profiles:[p],sim:null,nativeProfiles:true,origin:Date.now(),logs:[],queuedRows:[],schedulePendingLogs(){},
  crypto:require('node:crypto').webcrypto,serverBatch:0,serverStatusError:'',serverLost:false,
  window:{serverRequest:true,eccPerformance:{hostSummary:()=>({cpu:3})},eccDiagnostic(){}},
  document:{querySelector:()=>modal},logServer(){},duration:()=> '00:00:01',
  runServers:async(action,[item])=>{calls.push([action,item.pid]);return {completed:1}}}
vm.runInNewContext(read('header').split('// Keep the card')[0].replace(/;globalThis.eccScriptTrace.*$/m,'')+
  part('function appendServerLogs','function schedulePendingLogs')+
  part('function serverLocked','if(nativeProfiles&&window.chrome?.webview)attachLanControls')+
  part('function serverExclusion','function confirmServers')+';attachLanControls(host)',context)
function send(action='status',revision='',expires=Date.now()+5000){
  receive({data:{type:'lan.dispatch',id:'fixture',action,revision,prefix:'MC',peer:'fixture',device:'device-a',expires}})
  return out.result
}
const t=p.observedAt
context.Date=class extends Date{static now(){return t}}
p.history=[[{time:t,value:3,secret:'private-extra'},{time:t+1,value:'private-value'}],
  [{time:t,value:2},{time:t+2,value:4}]]
context.appendServerLogs([{prefix:'MC',level:'WARN',text:'private-chat',diagnosticTime:'private-date'},
  {prefix:'MC',level:'ERROR',text:'private-token'},{prefix:'unknown',text:'private-other'},
  {botJournal:true,text:'private-discord'},{text:'private-program'}])
context.eccLanState('MC','Server process running.')
context.eccLanState('MC','private-message')
const state=send(),first=state.servers[0]
let reviews=0
context.window.eccExit=restart=>{assert.equal(restart,false);reviews++}
modal=true
assert.equal(send('exit-review').ok,false)
modal=false
assert.equal(send('exit-review').ok,true)
assert.equal(reviews,1)
assert.deepEqual(first.history,[[t,3,2],[t+1,null,null]])
assert.deepEqual(state.logs.map(l=>[l.source,l.level,l.text]),[
  ['MC','ERROR','Server output · Lines 2 · Warnings 1 · Errors 1'],['MC','INFO','Server process running.']])
context.eccLanOutput('MC','INFO','private-name joined the game')
context.eccLanOutput('MC','INFO','default (1): private-name')
context.eccLanOutput('MC','INFO','private-secret')
const details=send().logs
assert(details.some(e=>e.text==='A player joined the game.'))
assert(details.some(e=>e.text==='Players reported online · 1'))
assert(!JSON.stringify(details).includes('private-'))
context.logs.push({serial:1,source:'Program',level:'WARN',message:'private-diagnostic'},
  {serial:2,source:'Discord',level:'CHAT',message:'private-chat'},
  {serial:3,source:'Program',level:'ERROR',message:'private-token'})
const summaries=send().logs.filter(l=>l.system)
assert.equal(summaries.length,2)
assert.equal(summaries.find(l=>l.source==='Program').total,2)
assert.equal(summaries.find(l=>l.source==='Discord').total,1)
assert(!JSON.stringify(summaries).includes('private-'))
assert.deepEqual(send().logs.filter(l=>l.system),summaries)
for(let i=0;i<32;i++)context.eccLanOutput('MC','INFO','private-name joined the game')
assert.equal(send().logs.filter(l=>l.text==='A player joined the game.').length,33)
for(let i=0;i<160;i++)context.eccLanOutput('MC','WARN','private-name left the game')
const burst=send().logs
assert.equal(burst.filter(l=>l.text==='A player left the game.').length,120)
assert.equal(new Set(burst.filter(l=>l.id).map(l=>l.id)).size,121)
assert(burst.some(l=>l.text==='Server output · Lines 197 · Warnings 161 · Errors 1'))
assert(!JSON.stringify(burst).includes('private-'))
console.log('PASS repeated permitted events, current totals after bursts, same-game profile separation and private output exclusion')
context.sim=p
context.series=[...Array(6),Array.from({length:65},(_,i)=>({time:t+i,value:i})),[]]
assert.equal(send().servers[0].history.length,60)
context.sim=null
assert.equal(first.canStart,false)
assert.equal(first.canStop,true)
assert.equal(JSON.stringify(state).includes('private-'),false)
p.setup.revision='A'.repeat(64)
assert.equal(send().servers[0].configRevision,p.setup.revision)
p.setup.revision='private-revision'
assert.equal(send('stop',first.revision,0).ok,false)
assert.equal(send('start',first.revision).ok,false)
assert.equal(send('send',first.revision).ok,false)
modal=true
assert.equal(send('stop',first.revision).ok,false)
modal=false
p.pid++
assert.equal(send('stop',first.revision).ok,false)
const next=send().servers[0].revision
assert.equal(send('stop',next).ok,true)
assert.equal(send('stop',next).ok,false)
p.observedAt-=10000
assert.deepEqual(send().servers[0].history,[])
assert.equal(send().servers[0].canRestart,false)
assert.deepEqual(calls,[['Stop',124]])
console.log('PASS LAN snapshot filtering, stale and duplicate actions, operation eligibility, confirmation conflict and process identity')
async function testWorkspace(){
  p.observedAt=t
  await new Promise(resolve=>setImmediate(resolve))
  assert.equal(send().servers[0].outcome.state,'completed')
  const originalRun=context.runServers
  for(const state of ['cancelled','skipped','unconfirmed']){
    let settle
    context.runServers=()=>new Promise(resolve=>settle=resolve)
    const revision=send().servers[0].revision
    assert.equal(send('stop',revision).ok,true)
    assert.notEqual(send().servers[0].outcome.revision,revision)
    settle({[state]:1})
    await new Promise(resolve=>setImmediate(resolve))
    assert.deepEqual(send().servers[0].outcome,{action:'stop',state,device:'device-a',revision})
  }
  context.runServers=originalRun
  console.log('PASS post-ack outcomes are distinct from queue acceptance and bound to request revision and device')
  p.id='mc'
  p.setup={revision:'A'.repeat(64),protocol:'STDIN',auto:true,password:'private-secret'}
  context.gameTools=()=>({'Item Spawner':'pack'})
  context.commandApps={'Item Spawner':'Items'}
  const writes=[]
  context.window.serverRequest=async(op,server,args)=>{
    if(op==='players')return {result:{players:['Example','token=private-secret']}}
    writes.push(args)
    return {result:{outcome:'adapter_returned',route:'STDIN'}}
  }
  context.window.agentRequest=async()=>({providers:[{provider:'local',endpoint:'private-local',model:'demo'}]})
  context.window.discordRequest=async()=>({settings:{channelId:'123456789012345678'},messages:[],token:'private-secret'})
  context.window.operationRequest=async()=>({schedules:[],password:'private-secret'})
  context.window.toolRequest=async()=>({result:{entries:[{command:'list',label:'List',script:'private-path'}],total:1}})
  async function task(family,op,args={},prefix='',device='one'){
    out=null
    receive({data:{type:'lan.dispatch',action:'workspace',expires:t+3000,id:'test',prefix,revision:JSON.stringify({family,op,args,device})}})
    await new Promise(resolve=>setImmediate(resolve))
    assert.equal(out.type,'lan.result')
    assert(!JSON.stringify(out).includes('private-'))
    return out.result
  }
  // Revoke while a provider lookup is suspended. Neither a queued nor a
  // resumed request may send, and a subsequent active session must work.
  const priorDiscord=context.window.discordRequest,priorAgent=context.window.agentRequest
  for(const discord of [true,false]){
    const sends=[],lookup=Promise.withResolvers(),entered=Promise.withResolvers()
    const key=discord?'discordRequest':'agentRequest'
    context.window[key]=async op=>{
      if(op==='Get'){entered.resolve();return lookup.promise}
      sends.push(op)
      return {text:'ok'}
    }
    const request=()=>task('social',discord?'discord-send':'agents-chat',{id:discord?'123456789012345678':'local',text:'hello'})
    const delayed=request()
    await entered.promise
    authorized=false
    lookup.resolve(discord?{connected:true,settings:{channelId:'123456789012345678'}}:{providers:[{provider:'local',endpoint:'host',model:'demo'}]})
    assert.equal((await delayed).ok,false)
    assert.equal((await request()).ok,false)
    assert.deepEqual(sends,[])
    authorized=true
    assert.equal((await request()).ok,true)
    assert.deepEqual(sends,[discord?'Send':'Chat'])
  }
  context.window.discordRequest=priorDiscord
  context.window.agentRequest=priorAgent
  console.log('PASS delayed Discord and AI revocation blocked all sends, authorized controls sent once each')
  const previous={...p}
  p.setup={revision:'a'.repeat(64),directory:'d:\\private-folder'}
  let selected
  context.window.planningRequest=async(op,args)=>{
    selected=structuredClone(args.targets)
    return {op,count:args.targets?.length,prefix:args.prefix}
  }
  assert.equal((await task('performance','History',{range:'week',prefix:'MC'})).view.prefix,'MC')
  assert.equal((await task('performance','History',{range:'week',prefix:'UNKNOWN'})).ok,false)
  assert.equal((await task('performance','Schedule')).ok,false)
  p.online=false
  assert.equal((await task('performance','Capacity',{targets:[{prefix:'MC'}]})).view.count,1)
  assert.deepEqual(selected,[{prefix:'MC',revision:p.setup.revision,drive:'D:'}])
  for(const targets of [[{prefix:'MC',drive:'C:'}],[{prefix:'MC',directory:'E:'}],[{prefix:'MC'},{prefix:'MC'}]]){
    assert.equal((await task('performance','Capacity',{targets})).ok,false)
  }
  context.window.planningRequest=async()=>{p.setup.revision='b'.repeat(64);return {count:1}}
  assert.equal((await task('performance','Capacity',{targets:[{prefix:'MC'}]})).ok,false)
  console.log('PASS capacity accepts prefixes only, derives local drive, rejects duplicate and changed profiles')
  Object.assign(p,previous)
  const {version}= (await task('game','overview',{},'MC')).view
  let reviews=0
  context.window.profileMaintenance=async(server,tool,mode)=>{
    assert.equal(server,p)
    assert.equal(tool,'verify')
    assert.equal(mode,'offline')
    return {severity:++reviews===1?'blocked':'private-secret',discovery:{java:'private-path'},
      findings:[{message:'C:/private-path'},{message:'token=private-secret'}]}
  }
  assert.equal((await task('game','verify',{version:'stale'},'MC')).ok,false)
  assert.equal((await task('game','verify',{version},'MC')).view.severity,'blocked')
  assert.equal((await task('game','verify',{version},'MC')).view.severity,'untested')
  assert.equal(reviews,2)
  assert.deepEqual((await task('game','players',{version},'MC')).view.players,['Example'])
  assert.equal((await task('game','catalog',{version,tab:'Commands'},'MC')).view.entries.length,1)
  for(const args of [{version,text:'list'},{version:'stale',confirmed:true,text:'list'},{version,confirmed:true,text:'a\nb'}])
    assert.equal((await task('game','command',args,'MC')).ok,false)
  assert.equal((await task('game','chat',{version,confirmed:true,text:'hello'},'MC')).ok,true)
  assert.equal(writes.length,1)
  assert.equal((await task('manage','profile',{},'MC')).view.settings.auto,true)
  assert.equal((await task('manage','update',{revision:p.setup.revision,changes:{args:'invalid'}},'MC')).ok,false)
  assert.equal((await task('manage','schedules')).view.schedules.length,0)
  assert.equal((await task('social','agents-list')).view.targets.length,1)
  assert.equal((await task('social','discord-list')).view.targets.length,1)
  assert.equal((await task('social','discord-send',{id:'unknown',text:'test'})).ok,false)
  context.window.toolRequest=async()=>({result:{minecraft:{mods:[
    {name:'Example.jar',enabled:true,size:100,folder:'private-path'},{name:'token=private-secret.jar'}]}}})
  const mods=(await task('mods','list',{page:1},'MC')).view
  assert.equal(mods.items[0].name,'Example.jar')
  assert.equal(mods.editable,false)
  assert.equal((await task('mods','install',{version:mods.version,confirmed:true},'MC')).ok,false)
  p.online=false
  let applied=0
  context.window.toolRequest=async(_,server,q)=>{
    assert.equal(server,p)
    if(q.operation==='Inspect')return {result:{minecraft:{mods:[],protectedPack:true,packName:'Fixture',packVersion:'1.0'}}}
    if(q.op==='Search'&&q.packs)return {result:{items:[{id:10,name:'Fixture'}]}}
    if(q.op==='Versions'&&q.packs&&q.projectId==='10')return {result:{versions:[{id:50,name:'Pack 2',available:true}]}}
    assert(q.updatePack&&q.packs&&q.targets[0].fileId==='50')
    if(q.op==='Plan')return {result:{plan:{ok:true,changes:[{projectId:'10',fileId:'51'}],removedJars:['custom.jar'],packGameVersion:'1.20.1',packLoader:'Forge',requiresProjectConfirmation:true,oldJarCount:2,token:'private-plan'}}}
    assert(q.op==='Apply'&&q.token==='private-plan'&&q.confirmedProjectId==='10')
    applied++
    return {result:{transactionId:'private-transaction'}}
  }
  const pack={version:(await task('mods','list',{},'MC')).view.version,section:'ServerPack'}
  const listing=(await task('mods','search',{...pack,query:'Fixture',packs:true},'MC')).view.items[0].key
  const release=(await task('mods','details',{...pack,listing},'MC')).view.items[0]
  const plan=(await task('mods','details',{...pack,key:release.key},'MC')).view
  assert.equal(plan.oldJarCount,2)
  assert.equal(plan.zip,51)
  assert.equal(plan.removedJars.join(','),'custom.jar')
  const apply={...pack,key:plan.key,confirmed:true}
  assert.equal((await task('mods','install',apply,'MC','two')).ok,false)
  assert.equal((await task('mods','install',{...apply,confirmed:false},'MC')).ok,false)
  assert.equal((await task('mods','install',apply,'MC')).view.updated,true)
  assert.equal((await task('mods','install',apply,'MC')).ok,false)
  assert.equal(applied,1)
  p.online=previous.online
  p.id='pz'
  context.window.toolRequest=async()=>({result:{pz:{mods:[]},market:{items:[]}}})
  const a=(await task('mods','list',{},'MC')).view.version
  const b=(await task('mods','list',{},'MC','two')).view.version
  assert.notEqual(a,b)
  assert.equal((await task('mods','search',{version:a,query:'test'},'MC','two')).ok,false)
  assert.equal((await task('mods','search',{version:a,query:'test'},'MC')).ok,true)
  assert.equal((await task('mods','search',{version:b,query:'test'},'MC','two')).ok,true)
  p.id='mc'
  context.window.profileMaintenance=async()=>({state:'Direct',argumentForwarding:'direct',path:'private-path'})
  assert.equal((await task('launcher','inspect',{},'MC')).view.state,'Direct')
  context.window.discordRequest=async()=>({settingsRevision:'fixture',settings:{channelId:'123456789012345678',replies:[]},token:'private-secret'})
  assert.equal((await task('integration','embeds')).view.targets.length,1)
  assert.equal((await task('integration','reply-delete',{id:'test',confirmed:true,revision:'stale'})).ok,false)
  context.window.agentRequest=async()=>({providers:[{provider:'codex',revision:'fixture',endpoint:'',model:'test',key:'private-secret'}]})
  assert.equal((await task('integration','providers')).view.providers[0].model,'test')
  console.log('PASS browser tools, target checks, version checks, projections and mocked game chat')
}
testWorkspace().catch(error=>{console.error(error);process.exitCode=1})
