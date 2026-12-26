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
