'use strict'
// CPU-only benchmark of the production draw loop. Canvas, DOM and animation
// are stubs. This does not measure WebView rasterization or host frame times.
const assert=require('node:assert/strict')
const fs=require('node:fs')
const src=fs.readFileSync(require('node:path').join(__dirname,'../Desktop/Web/performance.js'),'utf8')
function section(start,end){
  const i=src.indexOf(start),j=src.indexOf(end,i)
  assert(i>=0&&j>i)
  return src.slice(i,j)
}
let trace=null
class Path2D{
  moveTo(x,y){trace?.push(['M',x,y])}
  lineTo(x,y){trace?.push(['L',x,y])}
  closePath(){trace?.push(['Z'])}
}
const metrics={calls:0}
const {ageAt,ageFraction}=new Function(`${section('const focusMs','function createLanes')};return {ageAt,ageFraction}`)()
const full=1800000
for(const [ms,pos] of [[0,0],[60000,.35],[180000,.60],[600000,.85],[full,1]]){
  assert.equal(ageFraction(ms,full,full,true),pos)
  if(ms&&ms<full){
    const x=t=>ageFraction(t,full,full,true)
    const incoming=x(ms)-x(ms-1),outgoing=x(ms+1)-x(ms)
    assert(Math.abs(incoming/outgoing-1)<.0001,'Preview velocity jump at '+ms)
  }
}
assert.equal(ageFraction(60000,full,full),Math.log1p(2)/Math.log1p(60),'Keep original motion until approved')
for(const span of [1500,60000,600000,full]){
  let last=0,speed=Infinity
  for(let ms=500;ms<=span;ms+=500){
    const position=ageFraction(ms,span,span,true)
    assert(position>last&&position-last<speed,'Strict deceleration across preview bands at '+ms)
    assert(Math.abs(ageAt(position,span,span,true)-ms)<.001,'Accurate preview hover at '+ms)
    speed=position-last
    last=position
  }
  assert.equal(last,1)
}
const share=new Function(`const valid=Number.isFinite;${section('function sharedDisk(', 'return {\n    sensors,')};return sharedSample`)()
const safe=share({time:4,players:0,host:{cpuName:'CPU',cpuDetail:'private',disks:[{drive:'C:',mediaType:'SSD',serial:'private'}]},ai:{models:['private']},servers:['private']})
assert.equal(safe.players,0)
assert.equal(safe.host.disks[0].mediaType,'SSD')
assert(!JSON.stringify(safe).includes('private'))
const draw=new Function('Path2D','metrics',`
  ${section('const focusMs','function createLanes')}
  ${section('const history=[]','const log=')}
  const fraction=ageFraction
  ageFraction=(age,span,range)=>{metrics.calls++;return fraction(age,span,range)}
  ${section('const timeAxes=', 'function chart(')}
  const blank=()=>{},ctx={setTransform:blank,clearRect:blank,createLinearGradient:()=>({addColorStop:blank}),fill:blank,stroke:blank,beginPath:blank,arc:blank}
  const value={},other={},summary={},note={},topLabel={},ago={},mid={},older={},empty={},sendLimit={}
  const proposedCurve=false,temperature=null,reduced={matches:false}
  const thermal=false,gpu=false,memory=null
  ${section('const hasReading=r=>','const vramLabel=')}
  let preview=false
  const box={style:{setProperty:blank}},canvas={setAttribute:blank},devicePixelRatio=1
  const title='Network',key='rx',second=['tx',violet,'In','Out'],unit='',scale=100,color=cyan,network=true
  const document={documentElement:{}},getComputedStyle=()=>({getPropertyValue:()=>''})
  const label=()=>'',extra=null,paused=false,animateBands=blank,inspect=blank
  let points,horizon,end,span,w,height,from,right,expanded=false
  ${section('let primaryValues=','return {draw,box')}
  return (rows,profile)=>{expanded=profile?'profile':false;draw(rows,0,rows.at(-1).time,[420,180]);return summary.textContent}
`)(Path2D,metrics)
for(const n of [1200,3600,7200]){
  const rows=Array.from({length:n},(_,i)=>({time:i*500+(i>600?7000:0),identity:i<250?1:2,rx:i%113?i%100:null,tx:i<5?null:i%71}))
  const batch=()=>{
    const copy=rows.slice()
    for(let i=0;i<6;i++)draw(copy,n===7200)
  }
  trace=[]
  const summary=draw(rows,n===7200)
  assert.match(summary,/Max 99/)
  assert(trace.filter(p=>p[0]==='M').length>=12)
  const digest=require('node:crypto').createHash('sha256').update(JSON.stringify([summary,trace])).digest('hex')
  assert.equal(digest,{
    1200:'7f76871c2109a8e2bd0195e1ff22e20d3693f2d60049609934afb941449e49c5',
    3600:'f2186f944a5f6fbbbf70b7f09de73d79b2a7602042ce496f0a5714f0b698cac6',
    7200:'3436c854e7a7bfb7e9499ed3f5f23f4fcc33e7a7be4c3358021bade431600490'
  }[n])
  trace=null
  metrics.calls=0
  batch()
  assert.equal(metrics.calls,n,'one coordinate per row across twelve series')
  for(let i=0;i<25;i++)batch()
  const cpu=process.cpuUsage(),times=[]
  for(let i=0;i<100;i++){
    const before=performance.now()
    batch()
    times.push(performance.now()-before)
  }
  const used=process.cpuUsage(cpu)
  times.sort((a,b)=>a-b)
  console.log({n,digest,medianMs:times[50],p95Ms:times[94],cpuMs:(used.user+used.system)/1000})
}
// Reuse the largest buffers with a much shorter history and invalid readings.
trace=[]
const short=[{time:0,rx:2,tx:null},{time:500,rx:'3',tx:Infinity},{time:1000,rx:4}]
assert.equal(draw(short,false),'In Min 2 · Avg 3 · Max 4\nOut No samples')
assert.equal(trace.filter(p=>p[0]==='M').length,4)
trace=[]
assert.equal(draw([{time:0}],false),'In No samples\nOut No samples')
assert.deepEqual(trace,[])
