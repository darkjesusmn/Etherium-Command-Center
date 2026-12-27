'use strict'
// Pure, offline catalog fixtures. No provider calls, local inventory or installs.
const assert=require('node:assert/strict')
const fs=require('node:fs'),vm=require('node:vm')
const {normalize,prepare,preview}=require('./Web/mod-plan.js')
const diagnostics=[]
globalThis.eccDiagnostic=(...args)=>diagnostics.push(args)
const release=(fileId='v1',extra={})=>({fileId,version:'1.0',gameVersions:['1.21.1'],loaders:['Fabric'],
  required:[],optional:[],conflicts:[],...extra})
const mod=(projectId,extra={},installed=null)=>({projectId,provider:'CF',name:'Identical title',
  author:'fixture',description:'private-fixture-token',files:[release('v1',extra)],installed})
const local={fileId:'v1',version:'1.0',manual:false,enabled:true}
const request={action:'install',key:'cf:a',fileId:'v1',gameVersion:'1.21.1',loader:'fabric',stopped:true}
const plan=(rows,options={})=>preview(rows,{...request,...options})
let blocked=0
function rejects(code,rows,options){
  const result=plan(rows,options)
  assert.equal(result.ok,false,code)
  assert.equal(result.previewOnly,true)
  assert(result.issues.some(v=>v.code===code&&v.message),code+' '+JSON.stringify(result.issues))
  blocked++
  return result
}
const partial=normalize([{name:'cf:a',fileName:'a.jar'},null,{projectId:128,provider:'CF',
  source:'javascript:alert(1)',cover:'https://cdn.example/cover?token=private-fixture-token'},
  {provider:'workshop',projectId:'9007199254740993',source:'https://steamcommunity.com/sharedfiles/filedetails/?id=9007199254740993'}])
assert.deepEqual(partial.map(v=>v.key),['cf:128','workshop:9007199254740993'])
assert.equal(partial[0].name,'')
assert.equal(partial[0].downloads,null)
assert.equal(partial[0].cover+partial[0].source,'')
assert.match(partial[1].source,/id=9007199254740993$/)
rejects('missing',[{name:'a',provider:'cf',fileName:'a.jar'}])
rejects('file',[{...mod('a'),files:[{...release(),fileId:undefined,fileName:'v1'}]}])
rejects('invalid',normalize([mod('a'),mod('a')]))
rejects('invalid',[{...mod('a'),files:[release(),release()]}])
rejects('invalid',[mod('a',{required:[{name:'b'}]})])
rejects('invalid',[mod('a',{required:'cf:b'})])
rejects('missing',[mod('a',{required:['cf:b']})])
rejects('file',[mod('a')],{fileId:''})
rejects('version',[mod('a',{gameVersions:[]})])
rejects('version',[mod('a')],{gameVersion:'1.20.1'})
rejects('loader',[mod('a')],{loader:'forge'})
rejects('client',[mod('a',{side:'client'})])
rejects('restricted',[mod('a',{restricted:true})])
rejects('stopped',[mod('a')],{stopped:false})
rejects('stopped',[mod('a')],{stopped:undefined})
rejects('action',[mod('a')],{action:'apply'})
rejects('absent',[mod('a')],{action:'update'})
rejects('installed',[mod('a',{},local)],{action:'install'})
const rows=[mod('a',{required:['cf:b','cf:c'],optional:['cf:e']}),
  mod('b',{required:['cf:d']}),mod('c',{required:['cf:d']}),mod('d'),mod('e')]
const original=JSON.stringify(rows),before=normalize(rows)
const result=plan(before)
assert.equal(result.ok,true)
assert.deepEqual(result.changes.map(c=>c.key),['cf:d','cf:b','cf:c','cf:a'])
assert.deepEqual(result.optional,['cf:e'])
assert.deepEqual(plan(rows,{optional:['cf:e','cf:other']}).changes.map(c=>c.key),['cf:d','cf:b','cf:c','cf:e','cf:a'])
assert.deepEqual(before,normalize(rows))
assert.equal(JSON.stringify(rows),original)
rejects('missing',rows.slice(0,-1),{optional:['cf:e']})
rejects('cycle',[rows[0],mod('b',{required:['cf:a']}),mod('c')])
rejects('restricted',[rows[0],mod('b',{restricted:true}),mod('c')])
rejects('conflict',[mod('a',{required:['cf:b'],conflicts:['cf:b']}),mod('b')])
rejects('conflict',[mod('a'),mod('b',{conflicts:['cf:a']},local)])
assert(plan([mod('a'),mod('b',{conflicts:['cf:a']},{...local,enabled:false})]).ok)
const versions={...mod('b'),files:[release(),release('v2')]}
const pin=fileId=>({key:'cf:b',fileId})
rejects('ambiguous',[mod('a',{required:['cf:b']}),versions])
rejects('file',[mod('a',{required:[pin('missing')]}),versions])
rejects('pin',[mod('a',{required:[pin('v1'),pin('v2')]}),versions])
const pinned=mod('a',{required:[pin('v2')]})
assert.equal(plan([pinned,versions]).changes[0].fileId,'v2')
assert.equal(plan([pinned,{...versions,installed:local}]).changes[0].action,'update')
rejects('pin',[pinned,{...versions,installed:local},mod('c',{required:[pin('v1')]},local)])
const needs=mod('a',{required:['cf:b']})
assert.deepEqual(plan([needs,mod('b',{},local)]).changes.map(c=>c.key),['cf:a'])
assert.deepEqual(plan([needs,mod('b',{},{...local,enabled:false})]).changes.map(c=>c.action),['enable','install'])
for(const action of ['disable','uninstall']){
  rejects('dependent',[mod('a',{},local),mod('b',{required:['cf:a']},local)],{action})
  assert.equal(plan([mod('a',{},local)],{action}).changes[0].action,action)
}
for(const protection of [{manual:true},{pack:true},{manual:undefined}]){
  const installed={...local,...protection}
  assert.deepEqual(rejects('manual',[mod('a',{},installed)],{action:'uninstall'}).changes,[])
  rejects('manual',[pinned,{...versions,installed}])
}
const disabled={...versions,projectId:'a',installed:{...local,enabled:false}}
assert.deepEqual(plan([disabled],{action:'enable'}).changes.map(v=>v.action),['enable'])
assert.deepEqual(plan([disabled],{action:'update',fileId:'v2'}).changes.map(v=>v.action),['update'])

// Multiple releases per project, shared libraries, repeated names and a deep chain.
const count=640
const large=Array.from({length:count},(_,i)=>({...mod(i),name:'Expansion '+i%80,
  category:i%2?'Maps':'Libraries',downloads:count-i,
  files:[release('legacy',{gameVersions:['1.20.1']}),release('v1',{required:
    i===count-1?[]:i%5===0?['cf:'+(i+1),'cf:'+(count-1)]:['cf:'+(i+1)]})]}))
diagnostics.length=0
const normalized=normalize(large)
const deep=plan(normalized,{key:'cf:0'})
assert(deep.ok)
assert.equal(deep.changes.length,count)
assert.equal(deep.changes[0].key,'cf:639')
assert.equal(deep.changes.at(-1).key,'cf:0')
large.at(-1).files[1].required=['cf:0']
rejects('cycle',large,{key:'cf:0'})
assert(diagnostics.length<=10)
assert.deepEqual(new Set(diagnostics.map(v=>v[0])),new Set(['DEBUG','CONTEXT','ERROR','PERF']))
assert(diagnostics.every(v=>Number.isFinite(v[3])&&v[3]>=0))
assert.doesNotMatch(JSON.stringify(diagnostics),/private-fixture-token|Expansion|cf:/)
delete globalThis.eccDiagnostic
const indexed=prepare([mod('a'),...Array.from({length:11998},(_,i)=>mod(String(i))),mod('last',{conflicts:['cf:a']},local)])
assert.equal(indexed.items.length,12000)
assert.equal(indexed.preview(request).issues[0].code,'conflict')
assert.equal(indexed.preview({...request,key:'cf:11997'}).ok,true)
const browser={performance,URL,eccDiagnostic(){throw Error('offline')}}
vm.runInNewContext(fs.readFileSync(require.resolve('./Web/mod-plan.js'),'utf8'),browser)
assert.equal(JSON.stringify(browser.eccModPlan.preview(rows,request)),JSON.stringify(result))
console.log('PASS offline preview, '+count+' projects, '+blocked+' blocked scenarios, bounded diagnostics and browser export')
