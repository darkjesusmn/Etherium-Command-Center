// Offline only. Compile production LAN grants and workspace guards in memory.
// Run the real desktop adapter with synthetic profiles and a recording worker.
// No account database, listener, browser process, game or network is involved.
const fs=require('node:fs'),assert=require('node:assert/strict'),vm=require('node:vm')
const {spawnSync}=require('node:child_process'),crypto=require('node:crypto').webcrypto
const read=file=>fs.readFileSync(__dirname+'/'+file,'utf8')
function between(source,start,end){
  const i=source.indexOf(start),j=source.indexOf(end,i+start.length)
  assert(i>=0&&j>i,'Production guard changed. Recheck '+start)
  return source.slice(i,j)
}
const api=read('Host/LanConsole.cs'),grants=read('Host/LanAccounts.cs')
const workspace=between(api,'if(path=="/api/workspace"){','if(!Authorized(grant))')
const guards=between(workspace,'var family=Read("family")','bool Authorized(')
const authorized=workspace.slice(workspace.indexOf('bool Authorized('))
const device=between(workspace,'if(Read("device")','{')
assert(api.includes('!usedTasks.TryAdd(taskId,now+180000)'))
assert(api.includes('bool Current()=>disposed==0&&!cancel.IsCancellationRequested&&Authorized(accounts.ResolveCurrent(token))'))
assert(read('Host/LanBridge.cs').includes('if(!valid()){result.TrySetCanceled();return;}'))
const code=[
  '#nullable enable','using System;using System.Linq;using System.Collections.Generic;using System.Text.Json;',
  'namespace Ecc.Desktop;',between(grants,'internal sealed record LanGrant','// One instance per host'),
  'public static class LanPolicyFixture {',
  'static bool Allowed(string role,string operation,string target,string browser,string current){',
  'var grant=new LanGrant("u",role,new[]{"MC"},"dev"){Actions=LanGrant.Preset(role).Concat(LanGrant.Optional(role)).ToArray(),CanManage=true};',
  'var body=JsonSerializer.SerializeToElement(new {family="mods",op=operation,prefix=target,device=browser,id=Guid.NewGuid(),args=new {}});',
  'var count=body.EnumerateObject().Count();string Read(string key)=>body.GetProperty(key).GetString()!;string prefix="";',
  'var q=new {ContentLength=body.GetRawText().Length};',
  'try{',device+'return false;',guards.replace('r.StatusCode=413;return;', 'return false;'),authorized,
  'return Authorized(grant)&&Authorized(grant with {Role=current});}catch(JsonException){return false;}}',
  'public static void Run(){',
  'foreach(var op in new[]{"list","identify","search","details","download","install","enable","disable","check","link","update"}){',
  'if(!Allowed("Owner",op,"MC","dev","Owner"))throw new Exception("Owner denied "+op);',
  'foreach(var role in new[]{"Administrator","Operator","Moderator","Observer","Viewer"})',
  'if(Allowed(role,op,"MC","dev",role)||Allowed("Owner",op,"MC","dev",role))throw new Exception("Permission mismatch "+op);',
  'if(Allowed("Owner",op,"MC","other","Owner")||Allowed("Owner",op,"","dev","Owner")||Allowed("Owner",op,"bad/name","dev","Owner"))throw new Exception("Scope mismatch");}',
  'foreach(var op in new[]{"manage","restore","apply","uninstall","import","preview","Manage","Mod"})',
  'if(Allowed("Owner",op,"MC","dev","Owner"))throw new Exception("Unexpected LAN action "+op);',
  'Console.WriteLine("PASS compiled LAN role, scope and device predicates for eleven allowlisted mod operations, role changes and unsupported actions.");}}'
].join('\n')
const check=spawnSync('pwsh.exe',['-NoProfile','-NonInteractive','-Command',
  "$ErrorActionPreference='Stop'; Add-Type -TypeDefinition ([Console]::In.ReadToEnd()); [Ecc.Desktop.LanPolicyFixture]::Run()"],
  {input:code,encoding:'utf8',windowsHide:true,timeout:20000})
assert.equal(check.status,0,check.error?.message||check.stderr)
process.stdout.write(check.stdout)
const t=Date.now()
let now=t,receive,reply,hook=null,checks=0
const profiles=['mc','mc','spt','pz','hy'].map((id,i)=>({id,prefix:['MC','MC2','SPT','PZ','HY'][i],
  checked:true,observedAt:t,online:false,setup:{revision:String(i+1).repeat(64)}}))
const [mc,mc2,spt,pz,hy]=profiles
const calls=[]
const host={addEventListener:(kind,fn)=>{receive=fn},postMessage:data=>{reply=structuredClone(data)}}
const window={eccDiagnostic(){},async toolRequest(tool,p,payload){
  assert.equal(tool,'game')
  calls.push({p,payload:structuredClone(payload)})
  const result={profileRevision:p.setup.revision}
  if(p.id==='mc')result.minecraft={version:'1.20',loader:'Forge',mods:[{name:p.prefix+'.jar',size:42,enabled:true,folder:'private-folder',projectId:1,managed:true,version:'2.0',providerFileId:'12'}]}
  if(p===mc2&&payload.operation==='Inspect')for(let i=1;i<5000;i++)result.minecraft.mods.push({name:i+'.jar',enabled:true})
  if(payload.op==='Identify')result.items=[{name:'60.jar',author:'Alice',release:'2',description:'Details',projectId:4,
    fileId:5,latestId:6,status:'Update available',update:true,folder:'private-folder'},{name:'unknown.jar',author:'private-author'}]
  if(p.id==='mc'&&payload.op==='Search')Object.assign(result,{items:[{id:'123',name:'Sample',source:'private-source',thumbnail:'private-image',summary:'token=private-secret',loaders:['Forge'],gameVersions:['1.20'],side:'Both'}],more:true})
  if(p.id==='mc')Object.assign(result.minecraft,{protectedPack:true,packProjectId:'18',packFileId:'19',
    packName:p===mc?'Test pack':'C:\\private-folder',packVersion:'1.2',packVersionSource:'folder'})
  if(p.id==='spt'){
    result.inventory={installed:['Server','Client','Headless',null].map(scope=>({scope,folder:'Same',enabled:true,canToggle:true,target:'private-folder'}))}
    Object.assign(result.inventory.installed[0],{projectId:'42',receiptVerified:true})
    Object.assign(result.inventory.installed[1],{projectId:'43',receiptVerified:false})
    result.inventory.installed.push({scope:'Server',folder:'Protected',enabled:true,warning:'protected',canToggle:false},
      {scope:'Server',folder:'Off',enabled:false,canToggle:true})
    result.downloads=[{modId:'9',versionId:'7',name:'One',version:'2',hash:'private-hash'}]
    result.forge={items:[{id:'9',name:'One',summary:'SPT listing',downloads:125}],versions:[{id:'7',version:'2',url:'private-url',required:[{id:8,name:'Core'}],fika:'Compatible'},
      {id:'8',version:'3',restricted:true,reason:'Publisher restricted',description:'Review before use'}]}
  }
  if(p.id==='pz'){
    result.pz={configHash:'private-hash',mods:[
      {id:'A',name:'Active',enabled:true,installed:true,workshopId:'11',subscribed:true},
      {id:'B',name:'Off',enabled:false,installed:true,workshopId:'12'},
      {id:'C',name:'Uncertain',enabled:false,installed:true,ambiguous:true},
      {id:'D',name:'Pending',enabled:false,installed:false,subscribed:true,workshopId:'15'}]}
    result.market={items:[{workshopId:'21',name:'New'}]}
    result.item={name:'New',workshopId:payload.workshopId,mods:[{id:'New'}],dependencies:[payload.workshopId==='22'?'99':'11'],warnings:[]}
  }
  if(p.id==='hy'){
    if(payload.op==='Identify')result.items=[{name:'Other.jar',disabled:true,status:'Unchecked'}]
    result.files=[{kind:'mod',name:'Example.jar',fileId:'private-id',enabled:true,projectId:42,version:'1',current:false,reviewHash:'A'.repeat(64)},
      {kind:'mod',name:'Other.jar',fileId:'private-off',enabled:false,projectId:2,current:true},
      {kind:'mod',name:'Other.jar',fileId:'private-on',enabled:true,projectId:3,current:true}]
    result.projects=[{projectId:101,name:'Project'}]
    if(payload.operation==='Mod'&&payload.op==='Search')result.items=[{id:101,name:'Project'}]
    result.failedChecks=2
  }
  if(payload.op==='History'){
    const Kind={mc:'Minecraft',hy:'Hytale',spt:'SptServer'}[p.id]
    const entry={Kind,Status:'Installed',CreatedUtc:'2026-01-01T00:00:00Z',Files:2,
      Id:'private-id',ReceiptHash:'private-hash',CanRestore:true,Packages:[
        {ProjectId:'12',FileId:'13',Name:'A',Path:'private-path'},{ProjectId:'14',State:'Disabled'}]}
    result.history=[entry,{...entry,Packages:[{ProjectId:'14',Name:'Old'}]},...Array(19).fill(entry)]
  }
  if(hook)hook(result)
  return {result}
}}
const context={host,window,profiles,performance,crypto,serverBatch:0,serverStatusError:'',serverLost:false,gameTools:()=>({}),
  Date:class extends Date{static now(){return now}}}
vm.runInNewContext(between(read('Web/header.js'),'function headerStatusFresh','function confirmedPlayerCount')+
  between(read('Web/desktop.js'),'function serverLocked','if(nativeProfiles&&window.chrome?.webview)attachLanControls')+
  ';attachLanControls(host)',context)
window.eccLanRequest=async op=>({allowed:op==='CheckWorkspace'})
async function task(p,op,args={},device='one',expires=now+4000,family='mods'){
  reply=null
  receive({data:{type:'lan.dispatch',action:'workspace',id:'fixture',expires,prefix:p.prefix,revision:JSON.stringify({family,op,args,device})}})
  await new Promise(resolve=>setImmediate(resolve))
  assert.equal(reply.type,'lan.result')
  assert(!JSON.stringify(reply).includes('private-'))
  if(reply.result.ok&&op!=='overview')assert.equal(calls.at(-1).p,p)
  return reply.result
}
async function allowed(p,op,args={},expected=null){
  const result=await task(p,op,args)
  assert(result.ok,p.id+' '+op)
  if(expected)assert.deepEqual(calls.at(-1).payload,expected)
  return result.view
}
async function denied(...args){
  const before=calls.length
  assert.equal((await task(...args)).ok,false,args[0].prefix+' '+args[1])
  assert.equal(calls.length,before,'Rejected operation reached the worker')
  checks++
}
const selected=(v,i=0)=>({version:v.version,key:v.items[i].key,confirmed:true,scope:'Client',folder:'other',prefix:'MC2',fileId:'other',projectId:3})
async function run(){
  for(const p of [mc,hy,spt,pz]){
    const {version}=await allowed(p,'list')
    if(p===hy){
      const inventory=await allowed(p,'list',{version})
      const matched=await allowed(p,'identify',{version},{operation:'Mod',op:'Identify',gameVersion:'',loader:'',automatic:true})
      assert.deepEqual([matched.items[0].key,matched.items[0].status],[inventory.items[1].key,'Unchecked'])
    }else if(p!==mc)await denied(p,'identify',{version})
    const request={op:'Search',query:'',page:1,...(p===pz?{operation:'PzMod',category:'All'}:
      p===spt?{operation:'SptMod'}:{operation:'Mod',packs:false,automatic:true})}
    const result=await allowed(p,'search',{version,query:''},request)
    assert(result.items.length)
    if(p===spt)assert.equal(result.items[0].description,'SPT listing')
    await denied(p,'search',{version,query:'token=private-secret'})
  }
  for(const p of [mc,hy,spt]){
    const {version}=await allowed(p,'list')
    const args={version,section:'Downloads',transactionId:'ignored',op:'Restore'}
    await denied(p,'details',args,'other')
    const journal=await allowed(p,'details',args,{operation:'Mod',op:'History'})
    assert.equal(journal.items.length,20)
    assert(journal.more&&!journal.items[0].CanRestore)
    assert.deepEqual(journal.items[0].Packages,[{Name:'A'}])
    assert.equal((await allowed(p,'details',{...args,page:2})).items.length,1)
    if(p!==spt)assert.deepEqual((await allowed(p,'details',{version,section:'Updates'})).items,
      [{id:'12',name:'A',fileId:13}])
  }
  for(const p of [mc,mc2]){
    const v=await allowed(p,'list',{},{operation:'Inspect'})
    assert.equal(v.items[0].name,p.prefix+'.jar')
    assert.equal(v.pack.name,p===mc?'Test pack':'')
    assert(v.pack.inferred&&v.pack.projectId===18&&v.pack.fileId===19)
    assert(!v.editable&&!v.items[0].canToggle)
    assert.deepEqual([v.items[0].release,v.items[0].bytes,v.items[0].fileId],['2.0',42,12])
    if(p===mc2){
      const version=v.version,before=calls.length
      await denied(p,'list',{version,page:2},'other')
      await denied(p,'identify',{version},'other')
      const second=await allowed(p,'list',{version,page:2})
      const last=await allowed(p,'list',{version,page:84})
      assert.deepEqual([last.version,last.total,last.items.length,last.more],[version,5000,20,false])
      assert.equal(second.version,version)
      assert.equal((await allowed(p,'list',{version})).items[0].key,v.items[0].key)
      assert.equal(calls.length,before)
      const identified=await allowed(p,'identify',{version,loader:'Fabric',file:'private-file'},
        {operation:'Mod',op:'Identify',gameVersion:'1.20',loader:'Forge',automatic:true})
      assert.equal(identified.items.length,1)
      const match=identified.items[0]
      assert.deepEqual([match.key,match.author,match.description,match.projectId,match.update],[second.items[0].key,'Alice','Details',4,true])
    }
    const search={version:v.version,query:'Sample',page:2,operation:'Apply',folder:'private-folder'}
    const market=await allowed(p,'search',search,{operation:'Mod',op:'Search',query:'Sample',page:2,packs:false})
    assert(market.more&&market.items[0].id==='123'&&market.items[0].loader==='Forge')
    await denied(p,'search',search,'other')
    await denied(p,'search',{...search,page:201})
    for(const op of ['search','details','download','install','enable','disable','check','link','update','manage','restore','apply','uninstall']){
      await denied(p,op,selected(v))
    }
  }
  await denied({prefix:'Unknown'},'list')
  await denied(mc,'list',{},'one',now-1)
  profiles.push({...mc,prefix:'mc'})
  await denied(mc,'list')
  profiles.pop()
  const s=await allowed(spt,'list',{},{operation:'SptMod',op:'List'})
  assert.equal(s.items[0].forgeId,'42')
  assert.equal(s.items[1].forgeId,undefined)
  assert.deepEqual(s.items.map(m=>m.scope),['Server','Client','Headless','Unknown','Server','Server'])
  assert.deepEqual(s.items.map(m=>m.canToggle),[true,false,false,false,false,true])
  assert(!s.downloads[0].key)
  await denied(spt,'details',{version:s.version,listing:'42'})
  await denied(spt,'details',{version:s.version,listing:s.items[1].key})
  for(const [listing,modId] of [[s.items[0].key,'42'],[s.downloads[0].listing,'9']])
    await allowed(spt,'details',{version:s.version,listing,modId:'999'},{operation:'SptMod',op:'Versions',modId})
  for(const i of [1,2,3,4])await denied(spt,'disable',selected(await allowed(spt,'list'),i))
  await denied(spt,'install',{version:s.version,key:s.items[0].key,confirmed:true})
  const view=await allowed(spt,'list'),chosen=selected(view)
  await denied(spt,'disable',chosen,'other')
  await denied(hy,'disable',chosen)
  await denied(spt,'disable',{...chosen,confirmed:false})
  await allowed(spt,'disable',chosen,{operation:'SptMod',op:'Disable',folder:'Same',scope:'Server'})
  await denied(spt,'disable',chosen)
  await allowed(spt,'enable',selected(await allowed(spt,'list'),5),{operation:'SptMod',op:'Enable',folder:'Off',scope:'Server'})
  const limited=await allowed(spt,'list')
  const restricted=await allowed(spt,'details',{version:limited.version,listing:limited.items[0].key})
  assert.equal(restricted.releases[0].required[0],'Core')
  assert.equal(restricted.releases[0].fika,'Compatible')
  assert.equal(restricted.releases[1].reason,'Publisher restricted')
  assert.equal(restricted.releases[1].description,'Review before use')
  await denied(spt,'download',{version:limited.version,key:restricted.releases[1].key,confirmed:true})
  const dl=await allowed(spt,'list')
  const market=await allowed(spt,'search',{version:dl.version,query:'One'},{operation:'SptMod',op:'Search',query:'One',page:1})
  const detail=await allowed(spt,'details',{version:dl.version,listing:market.items[0].key},{operation:'SptMod',op:'Versions',modId:'9'})
  await allowed(spt,'download',{version:dl.version,key:detail.releases[0].key,confirmed:true,url:'other'},{operation:'SptMod',op:'Download',modId:'9',versionId:'7'})
  for(const [i,op] of ['disable','enable'].entries()){
    const list=await allowed(pz,'list')
    assert.equal(list.items[2].canToggle,false)
    await allowed(pz,op,selected(list,i),{operation:'PzMod',op:i?'Enable':'Disable',configHash:'private-hash',modId:i?'B':'A',workshopId:i?'12':'11'})
  }
  const missing=await allowed(pz,'list')
  const bad=await allowed(pz,'details',{version:missing.version,workshopId:'22'})
  await denied(pz,'install',{version:missing.version,key:bad.key,ids:['New'],confirmed:true})
  for(const id of ['Wrong','New']){
    const {version}=await allowed(pz,'list')
    const listings=await allowed(pz,'search',{version,query:'Demo'})
    const info=await allowed(pz,'details',{version,listing:listings.items[0].key},{operation:'PzMod',op:'Details',workshopId:'21'})
    const add={version,key:info.key,confirmed:true,ids:[id],workshopId:'99',configHash:'other'}
    if(id==='Wrong')await denied(pz,'install',add)
    else await allowed(pz,'install',add,{operation:'PzMod',op:'Add',workshopId:'21',configHash:'private-hash',modIds:['New']})
  }
  const hyView=await allowed(hy,'list',{},{operation:'Hytale',op:'Files',reviewUpdates:true})
  assert(!JSON.stringify(hyView).includes('A'.repeat(64)))
  const hits=await allowed(hy,'search',{version:hyView.version,query:'Project'},{operation:'Hytale',op:'Search',query:'Project'})
  await allowed(hy,'link',{...selected(hyView),listing:hits.items[0].key},{operation:'Hytale',op:'Link',fileId:'private-id',projectId:101})
  await allowed(hy,'update',selected(await allowed(hy,'list')),{operation:'Hytale',op:'UpdateMod',fileId:'private-id',projectId:42,reviewHash:'A'.repeat(64)})
  await denied(hy,'update',selected(await allowed(hy,'list'),1))
  await allowed(hy,'disable',selected(await allowed(hy,'list')),{operation:'Hytale',op:'Toggle',fileId:'private-id'})
  await allowed(hy,'enable',selected(await allowed(hy,'list'),1),{operation:'Hytale',op:'Toggle',fileId:'private-off'})
  const status=await allowed(hy,'check',selected(await allowed(hy,'list')),{operation:'Hytale',op:'CheckMods'})
  assert.equal(status.failed,2)
  // The alternate Game Tools shortcut also writes local metadata.
  const gameArgs=['one',now+3000,'game']
  const overview=await task(hy,'overview',{},...gameArgs)
  const args={version:overview.view.version,action:'CheckMods'}
  const oldView=await allowed(hy,'list')
  await denied(hy,'hytale',args,...gameArgs)
  args.confirmed=true
  hy.launcherPending=true
  await denied(hy,'hytale',args,...gameArgs)
  hy.launcherPending=false
  assert((await task(hy,'hytale',args,...gameArgs)).ok)
  assert.deepEqual(calls.at(-1).payload,{operation:'Hytale',op:'CheckMods'})
  await denied(hy,'disable',selected(oldView))
  for(const p of [pz,spt,hy]){
    p.online=true
    const busy=await allowed(p,'list')
    assert(!busy.editable)
    await denied(p,'disable',selected(busy))
    p.online=false
    const stale=await allowed(p,'list')
    p.setup.revision='f'.repeat(64)
    await denied(p,'disable',selected(stale))
    const pending=await allowed(p,'list')
    p.pending=true
    await denied(p,'disable',selected(pending))
    p.pending=false
    await denied(p,'restore',selected(await allowed(p,'list')))
    await denied(p,'manage',selected(await allowed(p,'list')))
  }
  const v=await allowed(pz,'list')
  now+=601000
  pz.observedAt=now
  await denied(pz,'disable',selected(v))
  hook=result=>{result.profileRevision='stale'}
  assert.equal((await task(mc,'list')).ok,false)
  hook=null
  // Run the actual remote renderer with a tiny offline DOM. A cached SPT
  // release must be visible for review without exposing an Install button.
  const nodes=[],catalogs=[]
  const createElement=tag=>{
    const n={tag,dataset:{},textContent:'',classList:{add(){},toggle(){}},isConnected:true,
      append(){},replaceChildren(){},setAttribute(){},scrollIntoView(){},insertAdjacentHTML(){},
      closest:()=>({dataset:{name:current.prefix+' Mods'}})}
    nodes.push(n)
    return n
  }
  let choose,current
  const app={profiles,ownerDevice:'one',isOwner:true,granted:()=>true,ico:()=>'',record(){},
    body:createElement('section'),document:{createElement},queueMicrotask,performance,
    window:{eccModView:{
      tabs(body,selected,change,views){choose=change;assert(views.includes(selected))},
      catalog(body,options){
        catalogs.push(options)
        for(const row of options.rows)options.actions?.(row)
      }
    }},
    browserTask:async(family,op,prefix,args)=>{
      assert.deepEqual([family,prefix],['mods',current.prefix])
      return allowed(current,op,args)
    }}
  const remote=read('Web/remote.js')
  const settle=()=>new Promise(resolve=>setImmediate(()=>setImmediate(resolve)))
  async function mount(p){
    current=p
    current.observedAt=now
    nodes.length=catalogs.length=0
    vm.runInNewContext(read('Web/tools.js')+'\n'+between(remote,'function gameApp(','\n  }')+'\n}\n'+
      between(remote,'function modsApp(','function launchApp(')+';modsApp(body,"mods",prefix)',{...app,prefix:p.prefix})
    await settle()
  }
  await mount(spt)
  assert(catalogs.at(-1).rows.some(n=>n.name==='Client · Same'))
  choose('Downloads')
  await settle()
  assert(nodes.some(n=>n.textContent==='A'))
  assert(catalogs.at(-1).rows.some(n=>n.name==='One'&&n.guidance.includes('Preview and install')))
  assert(!nodes.some(n=>n.dataset.modAction==='install'))
  assert.equal(nodes.filter(n=>n.dataset.modAction==='disable').length,1)
  choose('Updates')
  assert(catalogs.at(-1).rows.some(m=>m.status==='Downloaded'&&m.name==='One'))
  assert.equal(nodes.filter(n=>n.textContent==='Check releases').length,2)
  for(const p of [mc,hy,pz]){
    await mount(p)
    choose('Downloads')
    await settle()
    if(p===pz)assert(catalogs.at(-1).rows.some(m=>m.id==='15'&&m.status==='Pending download'))
    else assert(nodes.some(n=>n.textContent==='A')&&!nodes.some(n=>n.textContent==='Restore backup'))
    choose('Updates')
    await settle()
    assert(catalogs.at(-1).rows.some(m=>p===pz?m.id==='11':m.managedId==='12'))
    assert.equal(nodes.some(n=>n.dataset.modAction==='check'),p===hy)
  }
  console.log('PASS four LAN mod adapters, host-resolved IDs, isolated SPT server toggles, local installation handoff, '+checks+' pre-worker refusals. Synthetic native replies only.')
}
run().catch(error=>{console.error(error);process.exitCode=1})
