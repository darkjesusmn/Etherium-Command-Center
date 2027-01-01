const assert=require('node:assert/strict')
const vm=require('node:vm')
const fs=require('node:fs')
const path=require('node:path')
const profiles=[{profile:'A',checked:true,online:true,observedAt:10000,players:0,playersObserved:9000,playersUntil:39000}]
const series=Array.from({length:6},()=>[])
const children=Array.from({length:7},()=>({querySelectorAll(){return this.labels=[{},{}]}}))
const picker={setAttribute(){}},menu={replaceChildren(){},append(){}}
let message,timeout
const ctx={
  MutationObserver:class{observe(){} disconnect(){}},
  profiles,series,Date:{now:()=>10000},serverStatusError:'',discordState:null,
  document:{addEventListener(){},createElement:()=>({setAttribute(){}})},
  window:{addEventListener(){},chrome:{webview:{addEventListener:(_,fn)=>message=fn}},eccPerformance:{sample(){}},eccDiagnostic(){}},
  setTimeout:fn=>timeout=fn,clearTimeout(){},paintPlots(){}
}
ctx.outboundSeries=[]
vm.runInNewContext(fs.readFileSync(path.join(__dirname,'../Desktop/Web/performance.js'),'utf8').split('window.eccPerformance=')[0],ctx)
vm.runInNewContext(fs.readFileSync(path.join(__dirname,'../Desktop/Web/header.js'),'utf8'),ctx)
const summary=(extra,error='')=>ctx.headerPlayerSummary([...profiles,{...profiles[0],...extra}],error,10000).total
assert.equal(summary({}),0)
assert.equal(summary({players:3}),3)
assert.equal(summary({playersUntil:10000}),'—')
assert.equal(summary({playersObserved:10001}),'—')
assert.equal(summary({playersObserved:undefined}),'—')
assert.equal(summary({playersObserved:-20000}),'—')
assert.equal(summary({online:false,players:3}),0)
for(const extra of [{checked:false},{unknown:true,online:false},{players:null},{players:-1},{observedAt:4000}]){
  assert.equal(summary(extra),'—')
}
assert.equal(summary({},'failed'),'—')
ctx.connectPerformanceHeader({children,dataset:{},querySelector:id=>id==='#disk-picker'?picker:menu},(index,text)=>children[index].title=text)
const host={ram:3,ramTotal:4,ramAvailable:1,gpuName:'Adapter',gpuSource:'Provider',gpu:20,disks:[],cpu:0}
const send=()=>message({data:{type:'performance.sample',time:10000,host}})
send()
assert.match(children[1].title,/75.0%.*Available 1.00 GiB/)
assert.match(children[2].title,/Adapter · Provider/)
assert.equal(children[0].labels[0].textContent,'0%')
assert.equal(children[0].labels[1].textContent,'—')
host.gpuName='Second'
send()
assert.equal(series[2].length,1)
timeout()
assert.equal(children[2].title,'No recent sample')
assert.equal(picker.disabled,true)
send()
assert.equal(picker.disabled,false)
console.log('PASS desktop host strip fixture')

