'use strict'
// In-memory webview and worker. No URLs are opened and no files are installed.
const assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs')
class Element {
  children=[]
  classList={add(){},toggle(){}}
  append(...items){this.children.push(...items)}
  replaceChildren(...items){this.children=items}
  setAttribute(){}
  insertAdjacentHTML(){}
  focus(){}
  find(label){return this.textContent===label?this:this.children.map(x=>x.find(label)).find(Boolean)}
}
async function exercise(){
  const bridgeSource=fs.readFileSync(__dirname+'/Web/wizard.js','utf8')
  const begin=bridgeSource.indexOf('let nextRequest=0')
  const timers=new Map()
  let tick=0,receive
  const transport={performance,setTimeout:(fn,ms)=>{timers.set(++tick,{fn,ms});return tick},
    clearTimeout:id=>timers.delete(id),window:{chrome:{webview:{
      postMessage(){},addEventListener:(_,fn)=>{receive=fn},removeEventListener:()=>{receive=null}
    }}}}
  vm.runInNewContext(bridgeSource.slice(begin,bridgeSource.indexOf('if(nativeProfiles)',begin)),transport)
  const pending=transport.request('tools.game',{operation:'Hytale',op:'DownloaderReauthorize'})
  receive({data:{requestId:2,progress:{stage:'Unrelated'}}})
  assert.equal(tick,1)
  for(const progress of [{url:'fixture'},{stage:'Downloading server package'},{stage:'Downloader progress 20/100'}]){
    receive({data:{requestId:1,progress}})
    assert.equal(timers.size,1)
    assert.equal(timers.get(tick).ms,40*60*1000)
  }
  assert.equal(tick,4)
  receive({data:{requestId:1,ok:true}})
  await pending
  assert.equal(timers.size,0)
  const body=new Element(),logs=[],opened=[],copied=[]
  const data={hytale:{downloader:true,path:'test',folder:'test',loginState:'Unknown'},files:[]}
  const state={inspected:1,data},p={id:'hy',prefix:'hy',profile:'Test',setup:{revision:1},tools:{'Hytale Manager':state}}
  let progress,finish
  const ctx={paths:{},ico:()=>'',performance,crypto:require('node:crypto'),nativeProfiles:true,serverLocked:()=>false,
    document:{createElement:()=>new Element()},navigator:{clipboard:{writeText:v=>copied.push(v)}},
    requestAnimationFrame:fn=>queueMicrotask(fn),queueMicrotask,window:{openDeviceLink:url=>opened.push(url),
      toolRequest:(_,profile,params,cb)=>new Promise(resolve=>{progress=cb;finish=resolve})}}
  vm.runInNewContext(fs.readFileSync(__dirname+'/Web/tools.js','utf8'),ctx)
  const render=()=>ctx.renderGameTool(body,'Hytale Manager',p,msg=>logs.push(msg))
  render()
  assert.ok(!body.find('Mods'))
  for(const tab of ['Login','Verify','Config','Live output','Updates','Install'])body.find(tab).onclick()
  assert.ok(!body.find('Start Downloader'))
  assert.ok(body.find('Verify files'))
  body.find('Updates').onclick()
  assert.ok(!body.find('Update Server'))
  assert.ok(body.find('Check Server Update'))
  body.find('Login').onclick()
  body.find('Renew Download Login').onclick()
  body.find('Renew Download Login').onclick()
  const code='TEST-1234',url='https://accounts.hytale.com/device?user_code='+code
  await progress({url,code})
  render()
  await progress({url,code})
  await progress({stage:'Downloader progress 1/100'})
  assert.deepEqual(opened,[url])
  assert.ok(body.find(code))
  await body.find('Copy code').onclick()
  await body.find('Copy URL').onclick()
  assert.deepEqual(copied,[code,url])
  const reopen=body.find('Reopen in default browser')
  reopen.onclick()
  await progress({stage:'Downloader login confirmed'})
  assert.ok(!body.find(code))
  reopen.onclick()
  assert.deepEqual(opened,[url,url])
  finish({result:data})
  await new Promise(resolve=>setImmediate(resolve))
  assert.equal(state.busy,false)
  assert.ok(logs.some(x=>x.includes('1/100')))
  assert.doesNotMatch(JSON.stringify([logs,state.history]),/TEST-1234|https:/)
  console.log('PASS Hytale tabs, duplicate approval, persistent prompt, copy, reopen, confirmation, Live Logs')
}
exercise().catch(e=>{console.error(e);process.exitCode=1})
