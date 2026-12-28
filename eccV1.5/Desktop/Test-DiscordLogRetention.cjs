// Exercise the real inbox, bounded pending queue and rendered row eviction.
const fs=require('node:fs'), path=require('node:path'), vm=require('node:vm')
const assert=require('node:assert/strict')
const source=fs.readFileSync(path.join(__dirname,'Web','desktop.js'),'utf8')
function section(from,to){
  const start=source.indexOf(from),end=source.indexOf(to,start)
  assert(start>=0&&end>start,from)
  return source.slice(start,end)
}
const rows=[],pending=[]
const ctx=vm.createContext({logs:rows,logSerial:0,queuedRows:pending,renderQueued:true,dropped:0,
  channel:'Program',parkedLogs:new Map(),selectDiscordTarget(){},updateDisplayText(cell,value){cell.data=value},
  window:{eccDiscord:{update(){}}},document:{createTextNode(){return {}},createElement(){
    return {hasAttribute(){return false},children:[],append(child){this.children.push(child);this.firstChild=this.children[0]},remove(){}}
  }}})
vm.runInContext([
  section('const discordSeen=','function discordDestination('),
  section('function acceptDiscord(','async function sendDiscordChat('),
  section('function appendEntry(','function openRequestEvidence('),
  section('function schedulePendingLogs(','function scheduleLogs(')
].join('\n'),ctx)
function notice(id,text){
  const snapshot={settings:{channels:[]},messages:[{author:'Patch',channelId:'123',time:0,id,text,bot:true}]}
  ctx.acceptDiscord(snapshot)
  ctx.acceptDiscord(snapshot) // replayed snapshot must not duplicate the delta
}
function flood(){
  for(let i=0;i<3200;i++)pending.push({source:'MCSV',level:'INFO',text:'mod '+i,time:'00'})
  ctx.schedulePendingLogs()
  assert.equal(pending.length,1000)
}
function paint(){
  for(const row of pending.splice(0))ctx.appendEntry(row.text,row.level,row.source,row.time)
  assert.equal(rows.length,500)
  assert.equal(new Set(rows.map(r=>r.row)).size,500)
}
const tags=['[ON SHIFT]','[STARTING]','[JOINABLE]','[STOPPED]','[OFF SHIFT]']
for(const tag of tags){notice(tag,tag);flood();paint()}
const discord=()=>rows.filter(r=>r.source==='Discord').map(r=>r.text.split('> ').at(-1))
assert.deepEqual(discord(),tags)
for(let i=0;i<180;i++)notice(i,'message '+i)
flood();paint()
assert.deepEqual(discord(),Array.from({length:100},(_,i)=>'message '+(80+i)))
console.log('PASS Discord replay deduplication, shift and lifecycle retention during 19,200 game lines, bounded rows and recent messages')
ctx.acceptDiscord({connected:true,settings:{channelId:'123',channels:[{id:'123'}],webhookName:'fallback'},messages:[{channelId:'123',id:'new',author:'Patch',bot:true,time:0,text:'ready'}]})
assert.equal(ctx.discordChannelLabel('webhook'),'#fallback')
ctx.applyDiscordLabels({channelNames:{'123':'server-news'},webhookChannelId:'123'})
assert.equal(ctx.discordChannelLabel('webhook'),'#server-news · 123')
assert.equal(pending.at(-1).text,'[#server-news · 123] <Patch> ready')
console.log('PASS webhook fallback and async bot channel label on queued Discord messages')
let composerUpdates=0,historyUpdates=0,filtered=false
ctx.selectDiscordTarget=()=>composerUpdates++
ctx.filteredDiscord=()=>filtered
ctx.renderDiscordHistory=()=>historyUpdates++
const fresh={connected:true,status:'Connected',messages:[],settings:{channelId:'123'}}
ctx.acceptDiscord(fresh)
ctx.acceptDiscord(fresh,[],true)
filtered=true
ctx.acceptDiscord(fresh,[],true)
assert.equal(composerUpdates,1)
assert.equal(historyUpdates,1)
ctx.acceptDiscord({...fresh,connected:false},[],true)
assert.equal(composerUpdates,2)
console.log('PASS message deltas preserve the composer, refresh filtered history and handle disconnect')
