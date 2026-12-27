// No network or server launch. Exercise the actual desktop request adapter.
const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict')
const read=name=>fs.readFileSync(__dirname+'/Web/'+name+'.js','utf8')
const source=read('desktop')
const part=(a,b)=>source.slice(source.indexOf(a),source.indexOf(b,source.indexOf(a)))
const p={prefix:'MC',profile:'Test',name:'Minecraft',players:1,capacity:8,pid:123,started:Date.now()-1000,
  checked:true,observedAt:Date.now(),online:true,setup:{revision:'private-revision',directory:'private-path'}}
let receive,out,calls=[],modal=false
const host={postMessage:m=>{out=structuredClone(m)},addEventListener:(type,fn)=>{receive=fn}}
const context={host,performance,profiles:[p],sim:null,nativeProfiles:true,origin:Date.now(),logs:[],queuedRows:[],schedulePendingLogs(){},
  crypto:require('node:crypto').webcrypto,serverBatch:0,serverStatusError:'',serverLost:false,
  window:{serverRequest:true,eccPerformance:{hostSummary:()=>({cpu:3})},eccDiagnostic(){}},
  document:{querySelector:()=>modal},logServer(){},duration:()=> '00:00:01',
  runServers:async(action,[item])=>{calls.push([action,item.pid]);return {completed:1}}}
vm.runInNewContext(read('header').split('// Keep the card')[0].replace(/;globalThis.eccScriptTrace.*$/m,'')+
  part('function appendServerLogs','function schedulePendingLogs')+
  part('function serverLocked','if(nativeProfiles&&window.chrome?.webview)attachLanControls')+
  part('function serverExclusion','function confirmServers')+';attachLanControls(host)',context)
function send(action='status',revision='',expires=Date.now()+5000){
  receive({data:{type:'lan.dispatch',id:'fixture',action,revision,prefix:'MC',peer:'fixture',expires}})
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
  const previous={...p}
  p.setup={revision:'a'.repeat(64)}
  context.window.planningRequest=async(op,args)=>({op,count:args.targets?.length,prefix:args.prefix})
  assert.equal((await task('performance','History',{range:'week',prefix:'MC'})).view.prefix,'MC')
  assert.equal((await task('performance','History',{range:'week',prefix:'UNKNOWN'})).ok,false)
  assert.equal((await task('performance','Schedule')).ok,false)
  p.online=false
  assert.equal((await task('performance','Capacity',{targets:[{prefix:'MC'}]})).view.count,1)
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
