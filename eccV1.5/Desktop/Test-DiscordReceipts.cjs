'use strict'
// Run the actual WebView request and Discord listeners with an in-memory bridge.
const assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs')
const source=fs.readFileSync(__dirname+'/Web/wizard.js','utf8')
const listeners=new Set(),requests=[],echoes=[]
const webview={
  postMessage:packet=>requests.push(packet),
  addEventListener:(_,listener)=>listeners.add(listener),
  removeEventListener:(_,listener)=>listeners.delete(listener)
}
let deadline
const ctx={performance,setTimeout:(fn,ms)=>{deadline=ms;return setTimeout(fn,ms).unref()},clearTimeout,window:{chrome:{webview}},discordState:null,
  acceptDiscord(state,incoming=state.messages){
    ctx.discordState=state
    echoes.push(...incoming.map(row=>row.id))
  }}
const start=source.indexOf('let nextRequest=0'),end=source.indexOf('if(nativeProfiles)',start)
// Exclude the whole guarded startup request. The test drives the first request itself.
const discord=source.indexOf('window.discordRequest=async'),startup=source.indexOf("window.discordRequest('Get')",discord)
const ready=source.lastIndexOf('\n',startup)
assert.ok(start>=0&&start<end&&end<discord&&discord<ready)
vm.runInNewContext(source.slice(start,end)+source.slice(discord,ready),ctx)
const receive=data=>{for(const listener of [...listeners])listener({data})}
const snapshot=settingsRevision=>({settingsRevision,settings:{channelId:'1'},connected:true,messages:[]})
const row=id=>({id,channelId:'1'})
async function test(){
  const send=()=>ctx.window.discordRequest('Send',{channelId:'1',text:'fixture',expectedRevision:'A'})
  const first=send()
  assert.equal(requests[0].profile.knownRevision,undefined)
  receive({requestId:1,type:'discord.state',result:snapshot('A')})
  assert.equal((await first).settingsRevision,'A')
  const prior=ctx.discordState.settings
  const pending=send()
  assert.equal(requests[1].profile.knownRevision,'A')
  assert.equal(requests[1].profile.expectedRevision,'A')
  receive({type:'discord.delta',requestId:null,error:null,connected:true,messages:[row('poll')]})
  assert.equal(ctx.window.eccChangesPending(),true)
  receive({type:'discord.delta',requestId:2,error:null,connected:true,messages:[row('send')]})
  const merged=await pending
  assert.equal(merged.settings,prior)
  assert.deepEqual(Array.from(merged.messages,m=>m.id),['poll','send'])
  assert.deepEqual(echoes,['poll','send'])
  const denied=send()
  receive({type:'discord.delta',requestId:3,error:'Attach Files',connected:true,messages:[]})
  await assert.rejects(denied,/Attach Files/)
  assert.deepEqual(echoes,['poll','send'])
  assert.equal(ctx.discordState.settings,prior)
  const stale=send()
  receive({type:'discord.state',requestId:4,error:'Settings changed',result:snapshot('B')})
  await assert.rejects(stale,/Settings changed/)
  const next=send()
  assert.equal(requests[4].profile.knownRevision,'B')
  receive({type:'discord.state',requestId:5,result:snapshot('C')})
  assert.equal((await next).settingsRevision,'C')
  const state=ctx.discordState
  const exporting=ctx.window.discordRequest('ExportReplies',{ids:[],expectedRevision:'C'})
  assert.equal(deadline,3600000)
  assert.equal(ctx.window.eccChangesPending(),true)
  receive({requestId:6,result:{saved:false}})
  assert.equal((await exporting).saved,false)
  assert.equal(ctx.discordState,state)
  assert.equal(ctx.window.eccChangesPending(),false)
  assert.equal(listeners.size,1)
  assert.equal(requests.length,6)
  console.log('PASS - Discord send delta merge, concurrent poll, errors, stale refresh and legacy full responses')
}
test().catch(error=>{console.error(error);process.exitCode=1})
