const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict')
const file=fs.readFileSync(__dirname+'/Web/desktop.js','utf8')
const frames=[],events=[],rendered=[]
let clock=0
const ui={nativeProfiles:true,discordReserve:100,profiles:[{name:'Alpha',prefix:'A'},{name:'Beta',prefix:'B'}],
  performance:{now:()=>clock},requestAnimationFrame:fn=>frames.push(fn),
  appendEntry(text,level,source,time,visible){visible.push(source);clock+=0.1},
  appendVisible(rows){rendered.push(...rows);clock+=2},
  filterLogs(){clock+=3},window:{eccDiagnostic:(...args)=>events.push(args)}}
vm.runInNewContext(file.slice(file.indexOf('let queuedRows='),file.indexOf('function showLogs(')),ui)
ui.appendServerLogs(Array.from({length:1600},(_,i)=>({prefix:i%2?'A':'B',text:String(i)})))
ui.appendServerLogs([{botJournal:true,text:'bot'},{text:'program'}])
function drain(){
  for(let i=0;frames.length&&i<200;i++){clock+=16.7;frames.shift()()}
  assert.equal(frames.length,0)
}
drain()
assert.equal(rendered.length,1000)
assert.deepEqual(rendered.slice(-4),['Beta','Alpha','Discord','Program'])
assert.ok(events.some(e=>e[0]==='WARN'&&e[2].endsWith('602')))
assert.ok(events.some(e=>e[0]==='PERF'&&e[2].includes('DOM append 2.0 ms, filter 3.0 ms')))
ui.appendServerLogs([{prefix:'A',text:'after'}]);drain()
assert.equal(rendered.at(-1),'Alpha')
console.log('PASS synthetic queue cap, two sources, bot and Program destinations, overload, DOM/filter timing, recovery')

// A foreground launch can stall before the first user interaction. Sampling
// should report that gap once, stop when idle and cancel when hidden.
const callbacks=new Map(),listeners={},samples=[]
let stamp=0,ticket=0
const target={addEventListener:(type,fn)=>{listeners[type]=fn},hidden:false,
  eccDiagnostic:(...args)=>samples.push(args)}
const start=file.indexOf('let sample=null'),end=file.indexOf('\n}',start)
assert(start>0&&end>start)
vm.runInNewContext(file.slice(start,end),{window:target,document:target,performance:{now:()=>stamp},
  requestAnimationFrame:fn=>{callbacks.set(++ticket,fn);return ticket},
  cancelAnimationFrame:id=>callbacks.delete(id)})
function tick(delta){
  assert.equal(callbacks.size,1)
  const [id,fn]=callbacks.entries().next().value
  callbacks.delete(id)
  fn(stamp+=delta)
}
tick(9)
tick(230)
for(let i=0;callbacks.size&&i<120;i++)tick(10)
assert.equal(callbacks.size,0)
assert.equal(samples.length,1)
assert.equal(samples[0][0],'PERF')
assert.match(samples[0][2],/^Startup sample\./)
assert.equal(samples[0][3],230)
listeners.click({type:'click'})
target.hidden=true
listeners.visibilitychange()
assert.equal(callbacks.size,0)
assert.equal(samples.length,1)
console.log('PASS bounded startup frame timing, slow interval and background cancellation')
