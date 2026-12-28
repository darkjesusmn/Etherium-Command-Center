'use strict'
// Standalone Chromium test. Only synthetic observations and local graph assets.
const fs=require('node:fs'),path=require('node:path'),{spawn}=require('node:child_process')
const wait=ms=>new Promise(r=>setTimeout(r,ms))
const roots=[process.env.ProgramFiles,process.env['ProgramFiles(x86)'],process.env.LOCALAPPDATA].filter(Boolean)
const browser=['Google/Chrome/Application/chrome.exe','Microsoft/Edge/Application/msedge.exe']
  .flatMap(name=>roots.map(root=>path.join(root,name))).find(file=>fs.existsSync(file))
if(!browser)throw Error('Graph test requires a local Chrome or Edge installation. No graph measurements were taken.')
const scratch=path.join(__dirname,'Host','obj')
fs.mkdirSync(scratch,{recursive:true})
const tmp=fs.mkdtempSync(path.join(scratch,'ecc-graph-test-'))
const child=spawn(browser,['--headless=new','--disable-background-networking','--host-resolver-rules=MAP * ~NOTFOUND','--no-first-run','--disable-sync','--no-default-browser-check','--remote-debugging-port=0','--user-data-dir='+tmp,'about:blank'],{windowsHide:true,stdio:'ignore',env:{...process.env,TEMP:tmp,TMP:tmp,TMPDIR:tmp}})
async function run(){
  const info=path.join(tmp,'DevToolsActivePort')
  for(let i=0;i<100&&!fs.existsSync(info);i++)await wait(100)
  const port=fs.readFileSync(info,'utf8').split('\n')[0]
  const target=(await (await fetch('http://127.0.0.1:'+port+'/json/list')).json()).find(t=>t.type==='page')
  const ws=new WebSocket(target.webSocketDebuggerUrl)
  await new Promise((r,f)=>{ws.onopen=r;ws.onerror=f})
  let id=0,pending={},errors=[]
  ws.onmessage=e=>{
    const m=JSON.parse(e.data)
    if(m.method==='Runtime.exceptionThrown'){
      const d=m.params.exceptionDetails
      errors.push(d.exception?.description||[d.text,d.url,d.lineNumber].join(' '))
    }
    if(m.id){pending[m.id](m);delete pending[m.id]}
  }
  const call=(method,params={})=>new Promise(r=>{pending[++id]=r;ws.send(JSON.stringify({id,method,params}))}).then(m=>{if(m.error)throw Error(m.error.message);return m.result})
  const js=async expression=>{
    const m=await call('Runtime.evaluate',{expression,returnByValue:true,awaitPromise:true})
    if(m.exceptionDetails)throw Error(m.exceptionDetails.exception.description)
    return m.result.value
  }
  try{
    await call('Runtime.enable')
    if(process.argv.includes('--board')){
      await board(call,js)
      if(errors.length)throw Error(errors.join('\n'))
      return
    }
    await call('Emulation.setDeviceMetricsOverride',{width:1600,height:900,mobile:false,deviceScaleFactor:1})
    const read=name=>fs.readFileSync(path.join(__dirname,'Web',name),'utf8')
    await js('document.head.appendChild(document.createElement("style")).textContent='+JSON.stringify(read('performance.css')))
    await js('window.ico=()=>"";window.metrics=[];window.eccDiagnostic=(level,area,msg,ms)=>metrics.push({level,area,msg,ms})')
    await js(read('performance.js'))
    const test=process.argv.includes('--stream')?stream:exercise
    const result=await js('('+test.toString()+')()')
    console.log(process.argv.includes('--json')?JSON.stringify(result):result)
    if(errors.length)throw Error(errors.join('\n'))
  }finally{
    await call('Browser.close').catch(()=>{})
    ws.close()
  }
}
// Exercise the desktop shell with a simulated sample stream. No host
// bridge, real server, physical monitor or Windows DPI changes involved.
async function board(call,js){
  const size=(width,height,deviceScaleFactor=1)=>call('Emulation.setDeviceMetricsOverride',{width,height,mobile:false,deviceScaleFactor})
  await call('Network.enable')
  await call('Network.setBlockedURLs',{urls:['http://*','https://*']})
  await size(1366,768)
  await call('Page.navigate',{url:require('node:url').pathToFileURL(path.join(__dirname,'Web/index.html')).href})
  for(let i=0;i<100&&!await js("typeof showPerformance==='function'&&document.readyState==='complete'");i++)await wait(50)
  await js('('+boardFixture.toString()+')()')
  // Wait for the final pair of canvases before measuring or capturing a
  // cold renderer. The independent timing matrix still counts startup stalls.
  for(let i=0;i<100;i++){
    if(await js("perfPage.textContent.includes('2250 MHz')&&perfPage.querySelectorAll('canvas[role=img][aria-label]').length===5"))break
    await wait(40)
  }
  await js('checkBoard()')
  const capture=process.argv.includes('--capture')
  if(capture){
    const out=path.join(__dirname,'Host/obj/phase7-board.png')
    fs.mkdirSync(path.dirname(out),{recursive:true})
    fs.writeFileSync(out,Buffer.from((await call('Page.captureScreenshot',{format:'png'})).data,'base64'))
    console.log(out)
  }
  for(const [w,h,scale] of [[1366,768,1],[1920,1080,1],[2560,1440,1],[1093,614,1.25],[1536,864,1.25],[2048,1152,1.25],[1280,720,1.5],[1707,960,1.5],[911,512,1.5]]){
    await size(w,h,scale)
    const heights=[]
    for(const height of ['default','50vh','collapsed']){
      await js(`document.body.classList.toggle('collapsed',${height==='collapsed'});document.body.style.setProperty('--drawer-size',${JSON.stringify(height==='50vh'?height:'')})`)
      await wait(180)
      heights.push(await js('checkBoard()'))
    }
    console.log({w,h,scale,heights})
  }
  await size(1366,768)
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'reduce'}]})
  await wait(220)
  await js('('+boardInteractions.toString()+')()')
  console.log('PASS header handoff, board layout, drive changes, reduced motion, preview, hidden draw counts and browser reset')
  await js('('+driveHistory.toString()+')()')
  console.log('PASS independent header disk history and automatic selection')
  await js('('+smallBoard.toString()+')()')
  for(const [width,height,dpr] of [[1024,640,1.5],[768,860,2],[640,800,2],[844,300,2],[390,690,3],[320,510,2]]){
    await size(width,height,dpr)
    await wait(200)
    console.log({width,height,dpr,...await js('checkSmallBoard()')})
  }
}
function smallBoard(){
  // Isolate the host-only panel at the space available below a browser shell.
  document.body.append(perfPage)
  perfPage.style.cssText='position:fixed;inset:0;z-index:100'
  perfPage.style.height='100dvh'
  perfPage.hidden=false
  eccPerformance.mount(perfPage)
  const p=nextPoint(0)
  p.host.cpuName='Intel(R) Core(TM) i9-14900KF 24-Core Processor'
  p.host.gpuName='NVIDIA GeForce RTX 4090 Laptop GPU'
  p.host.networkIn=1432.6
  p.host.networkOut=1125.4
  p.disk.read=3624.6
  p.disk.write=1078.2
  eccPerformance.sample({...p,time:Date.now()})
  window.checkSmallBoard=()=>{
    const grid=perfPage.querySelector('.pf-curves'),content=grid.parentElement
    const cards=[...grid.querySelectorAll('.pf-card')]
    const verticalScroll=content.scrollHeight>content.clientHeight+1
    const overflow=[perfPage,content,...cards,...grid.querySelectorAll('h3,small,.pf-key')].filter(el=>
      el.scrollWidth>el.clientWidth+1||el!==content&&el.scrollHeight>el.clientHeight+1)
    if(overflow.length)throw Error('Overflow '+innerWidth+' '+overflow.map(el=>[el.className,el.scrollWidth-el.clientWidth,el.scrollHeight-el.clientHeight]))
    const minPlot=Math.min(...cards.map(c=>c.querySelector('.pf-chart').clientHeight))
    if(cards.length!==5||minPlot<50||innerWidth>=640&&innerHeight>=600&&verticalScroll)throw Error('Host board fit '+[innerWidth,innerHeight,minPlot,verticalScroll])
    return {columns:getComputedStyle(grid).gridTemplateColumns.split(' ').length,minPlot,verticalScroll}
  }
}
async function driveHistory(){
  const initial=window.chrome.webview
  window.chrome.webview=new EventTarget()
  window.chrome.webview.postMessage=()=>{}
  const cloned=document.querySelector('#metrics').cloneNode(true)
  connectPerformanceHeader(cloned,()=>{})
  const now=Date.now()
  for(let i=0;i<4;i++){
    const p=nextPoint(i)
    p.host.disks=p.host.disks.map((d,j)=>({...d,busy:i+j*10}))
    chrome.webview.dispatchEvent(new MessageEvent('message',{data:{...p,type:'performance.sample',time:now-1500+i*500,eccDrive:'C:'}}))
  }
  for(const [id,expected] of [['D:','10,11,12,13'],['C:','0,1,2,3'],['D:','10,11,12,13']]){
    eccPerformanceDrive.set(id)
    if(series[4].map(p=>p.value).join(',')!==expected)throw Error('Lost or mixed history on '+id)
  }
  eccPerformanceDrive.set('')
  if(eccPerformanceDrive.get()||!eccPerformanceDrive.automatic())throw Error('Lost automatic drive selection')
  delete window.eccPerformanceDrive
  window.chrome.webview=initial
  eccPerformance.resetBrowser()
}
function boardFixture(){
  perfPage.id='fleetPerformance'
  dashboard.before(perfPage)
  const fixture=new EventTarget()
  fixture.postMessage=()=>{}
  attachShellCaption(document.querySelector('header'),document.querySelector('.preview-mode'),fixture)
  fixture.dispatchEvent(new MessageEvent('message',{data:{type:'desktop.frame',maximized:false}}))
  const start=Date.now()
  // Do not let the six-second stale cutoff turn the last resize cases into
  // tests of empty placeholders on a slower browser.
  Date.now=()=>start
  const disks=[{drive:'C:',mediaType:'SSD',busType:'NVMe',free:320,total:1000,busy:5,read:15,write:4},{drive:'D:',mediaType:'HDD',busType:'SATA',free:500,total:2000,busy:8,read:8,write:2}]
  window.nextPoint=i=>({
    time:start+i*500,players:24,disk:disks[0],
    host:{cpuName:'AMD Ryzen 9 7950X 16-Core Processor',cpu:35+11*Math.sin(i*.05)+3*Math.sin(i*.83),cpuTemp:63,
      ram:43+1.5*Math.cos(i*.023),ramTotal:64,ramSpeedMts:6000,ramType:'DDR5',ramTimings:'30-36-36-76',
      gpuName:'NVIDIA GeForce RTX 4080 SUPER',gpu:19+9*Math.cos(i*.1)+3*Math.sin(i*.71),gpuTemp:50,gpuClockMhz:2250,
      vram:5+Math.sin(i*.07),vramTotal:16,vramClockMhz:1400,networkIn:10+5*Math.sin(i*.1)+3*Math.cos(i*.58),
      networkOut:3+2*Math.cos(i*.12),disks:[{...disks[0],read:15+6*Math.cos(i*.05)+5*Math.sin(i*.48),write:5+4*Math.cos(i*.17)},disks[1]]}
  })
  for(let i=-3599;i<=0;i++){
    const p=nextPoint(i)
    eccPerformance.sample({...p,disk:p.host.disks[0]})
  }
  showPerformance()
  window.checkBoard=()=>{
    const check=[perfPage,...perfPage.querySelectorAll('.pf-content,.pf-card,.pf-card h3,.pf-curves,.pf-bar,.pf-card small:not([hidden])')]
    const overflow=check.filter(el=>el.scrollHeight>el.clientHeight+1||el.scrollWidth>el.clientWidth+1)
    if(overflow.length)throw Error('Board overflow at '+innerWidth+' × '+innerHeight+' '+overflow.map(el=>[el.className,el.scrollHeight-el.clientHeight,el.scrollWidth-el.clientWidth])+' sizes '+check.slice(0,3).map(el=>[el.clientWidth,el.clientHeight]))
    const cards=perfPage.querySelectorAll('.pf-card')
    if(!perfPage.textContent.includes('2250 MHz')||!perfPage.textContent.includes('6000 MT/s'))throw Error('Missing active hardware fixture')
    if(cards.length!==5||[...cards].some(c=>c.querySelector('.pf-chart').clientHeight<50))throw Error('Missing or undersized charts')
    const visible=[...document.querySelectorAll('header .metric')].filter(el=>el.clientWidth>0)
    if(visible.length!==2||!visible[0].textContent.includes('Players')||visible.some(el=>el.getBoundingClientRect().bottom>perfPage.getBoundingClientRect().top))throw Error('Expected compact header')
    return perfPage.clientHeight
  }
}
async function boardInteractions(){
  const settle=()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>requestAnimationFrame(r))))
  const click=label=>[...perfPage.querySelectorAll('button')].find(b=>b.textContent===label).click()
  if(perfPage.getAnimations({subtree:true}).some(a=>a.effect.target.matches('canvas')))throw Error('Motion active while reduced')
  eccPerformance.sample({...nextPoint(0),time:Date.now()})
  await settle()
  const drive=perfPage.querySelector('.pf-drive select')
  const diskCard=perfPage.querySelector('.pf-curves [data-tip="Open 30-minute Disk history"]')
  if(!diskCard.textContent.includes('320 GiB free · 1000 GiB total'))throw Error('Wrong automatic drive capacity')
  drive.value='D:'
  drive.dispatchEvent(new Event('change'))
  click('Preview curve')
  click('30m')
  await settle()
  const midpoint='−'+Math.round(eccGraphs.ageAt(.5,1800000,1800000,true)/6000)/10+'m'
  for(const label of ['SATA HDD','DDR5','6000 MT/s','30-36-36-76','2250 MHz','1400 MHz','Players 24','63 °C','50 °C',midpoint]){
    if(!perfPage.textContent.includes(label))throw Error('Missing '+label+' in '+perfPage.textContent)
  }
  const selected='500 GiB free · 2000 GiB total'
  if(!diskCard.textContent.includes(selected))throw Error('Wrong selected drive capacity')
  diskCard.click()
  await settle()
  if(!perfPage.querySelector('dialog[open] .pf-card')?.textContent.includes(selected))throw Error('Wrong disk detail capacity')
  click('Close')
  const missing=nextPoint(0)
  missing.host.disks[1]={...missing.host.disks[1],total:undefined}
  eccPerformance.sample(missing)
  await settle()
  if(!diskCard.textContent.includes('500 GiB free · Capacity unavailable')||diskCard.textContent.includes('GiB total'))throw Error('Missing total retained an old capacity')
  let draws=0
  const clear=CanvasRenderingContext2D.prototype.clearRect
  CanvasRenderingContext2D.prototype.clearRect=function(...args){
    if(this.canvas.matches('#fleetPerformance canvas[role=img]'))draws++
    return clear.apply(this,args)
  }
  for(const [tab,count] of [['Servers',5],['AI Metrics',3],['Host',5]]){
    click(tab)
    await settle()
    draws=0
    eccPerformance.sample({...nextPoint(1),time:Date.now()})
    await settle()
    if(draws!==count)throw Error('Unexpected '+tab+' draw count '+draws)
  }
  showDashboard()
  await settle()
  draws=0
  eccPerformance.sample(nextPoint(2))
  await settle()
  if(draws||document.body.classList.contains('pf-active')||!document.querySelector('header .metric').clientWidth)throw Error('Hidden board draw or header not restored')
  eccPerformance.resetBrowser()
  if(eccPerformance.hostSummary().samples.length||perfPage.children.length)throw Error('Browser history retained')
  dashboard.hidden=true
  perfPage.dataset.hostOnly='true'
  perfPage.hidden=false
  eccPerformance.mount(perfPage,'ignored')
  eccPerformance.sample({...nextPoint(1),time:Date.now()})
  await settle()
  if(['Servers','AI Metrics','Sensors'].some(label=>perfPage.textContent.includes(label)))throw Error('Browser gained desktop-only controls')
  if(!perfPage.textContent.includes('NVMe SSD')||perfPage.querySelector('.pf-range [aria-pressed=true]')?.textContent!=='10m')throw Error('Browser inherited old session state')
  eccPerformance.sample({time:Date.now(),host:{cpuName:' ',gpuName:'Unknown',gpuClockMhz:0,vramClockMhz:null,ramSpeedMts:0},disk:{drive:'Z:',mediaType:'Unspecified'},players:24})
  await settle()
  for(const label of ['CPU model unavailable','Core clock unavailable','GPU model unavailable','Clock unavailable','Data rate unavailable','Interface and media unavailable']){
    if(!perfPage.textContent.includes(label))throw Error('Missing fallback '+label)
  }
  click('Pause')
  click('Players 24')
  await settle()
  if(!perfPage.querySelector('dialog[open]'))throw Error('Missing player history')
  eccPerformance.resetBrowser()
  await settle()
  if(eccPerformance.hostSummary().samples.length||perfPage.children.length)throw Error('Browser retained active detail')
}
// Measure a warm tab separately from cold browser startup. No pixel reads or
// clock overrides during the measured interval. Exercise the real chart renderer.
async function stream(){
  const assert=(ok,why)=>{if(!ok)throw Error(why)}
  const raf=()=>new Promise(resolve=>requestAnimationFrame(resolve))
  const root=document.body.appendChild(document.createElement('section'))
  root.id='fleetPerformance'
  root.style.height='780px'
  root.textContent='Dashboard'
  const ready=performance.now()
  while(!performance.getEntriesByType('paint').length&&performance.now()-ready<1500)await raf()
  const base=Date.now()
  function feed(time,i){
    eccPerformance.sample({time,host:{cpu:50+40*Math.sin(i),cpuTemp:50+i%10,ram:4+i%17/10,ramTotal:16,
      gpu:i===30?99:i===31?1:45,gpuTemp:55,vram:2,vramTotal:8,networkIn:i%12,networkOut:i%3},
      disk:{drive:'D',read:i%5,write:i%7}})
  }
  for(let i=0;i<3600;i++)feed(base-(3600-i)*500,i)
  const opened=performance.now()
  eccPerformance.mount(root)
  const completed=()=>metrics.filter(m=>m.msg.startsWith('Rendered performance charts'))
  while(!completed().length){
    await raf()
    assert(performance.now()-opened<2500,'Timed out waiting for first graph batch')
  }
  const firstBoardMs=performance.now()-opened
  ;[...root.querySelectorAll('button')].find(el=>el.textContent==='30m').click()
  for(let i=0;i<6;i++)await raf()
  const costsAtStart=completed().length
  const intervals=[]
  let last=await raf(),next=last,sent=0
  while(sent<8||last<next){
    const current=await raf()
    intervals.push(current-last)
    last=current
    if(sent<8&&current>=next){
      feed(Date.now(),3600+sent++)
      next+=500
    }
  }
  const costs=completed().slice(costsAtStart).map(m=>m.ms)
  assert(costs.length>=sent,'Missing refresh during steady sampling')
  const beforeBurst=completed().length
  for(let i=0;i<12;i++){feed(Date.now(),3800+i);await raf()}
  const duringBurst=completed().length-beforeBurst
  for(let i=0;i<7;i++)await raf()
  assert(duringBurst>0,'New samples repeatedly canceled the last chart')
  assert(root.querySelector('.pf-key>span').textContent===+(50+40*Math.sin(3811)).toFixed(1)+'%','Latest reading not displayed')
  // Check both ends of a one-sample spike/trough in the compressed history.
  const card=root.querySelector('.pf-gpu'),plot=card.querySelector('canvas')
  assert(card.textContent.includes('Min 1%')&&card.textContent.includes('Max 99%'),'Compressed statistics lost a reading')
  const pixels=plot.getContext('2d').getImageData(0,0,Math.ceil(plot.width*.02),plot.height)
  const stroke=(from,to)=>pixels.data.slice(4*pixels.width*from,4*pixels.width*to).some((v,i)=>i%4===3&&v>160)
  assert(stroke(0,Math.ceil(plot.height*.2))&&stroke(Math.floor((plot.height-18)*.85),plot.height),'Compressed extrema missing')
  assert(!metrics.some(m=>m.level==='ERROR'),'Unexpected stream error')
  return {firstBoardMs:+firstBoardMs.toFixed(2),samples:sent,renderMs:costs.map(n=>+n.toFixed(2)),duringBurst,
    intervals:intervals.length,over16_67:intervals.filter(n=>n>16.67).length,maxMs:+Math.max(...intervals).toFixed(2)}
}
async function exercise(){
  const assert=(condition,reason)=>{if(!condition)throw Error(reason)}
  const raf=()=>new Promise(r=>requestAnimationFrame(r))
  // A newly mounted grid receives its first ResizeObserver measurement
  // before the three two-card paint callbacks.
  async function settle(){await raf();await raf();await raf();await raf()}
  const root=document.body.appendChild(document.createElement('section'))
  root.id='fleetPerformance'
  root.style.height='780px'
  const original=Date.now()
  // Keep sample ages exact while Chromium's compositor clock runs normally.
  Date.now=()=>original
  function sample(i){
    // A pointer can be rounded to the nearest CSS pixel in a compressed band.
    const gpu=Math.abs(i+60)<=2?95:Math.abs(i+240)<=8?80:Math.abs(i+1920)<40?88:24
    eccPerformance.sample({time:original+500*i,host:{cpu:i%2?75:25,cpuTemp:62,ram:3,ramTotal:8,gpu,gpuTemp:47,vram:2,vramTotal:8,networkIn:1,networkOut:1},
      disk:{drive:'D',read:10,write:5},servers:[{prefix:'TEST',name:'Demo',online:true,started:1,cpu:15,ram:2,players:1,read:2,write:1}],
      ai:{requestMs:900,promptTokens:400,outputTokens:140}})
  }
  const svg=document.createElementNS('http://www.w3.org/2000/svg','svg')
  svg.innerHTML='<polygon fill="red"/><polyline stroke="red"/>'
  svg.classList.add('plot')
  document.body.append(svg)
  for(const span of [20000,60000,600000,1800000,3600000]){
    const position=t=>eccGraphs.ageFraction(t,span,span)
    assert(position(0)===0&&position(span)===1,'Full width '+span)
    let speed=Infinity
    for(let age=500;age<span;age+=500){
      const delta=position(age)-position(age-500)
      assert(delta>0&&delta<speed,'Continuous deceleration '+age)
      assert(Math.abs(eccGraphs.ageAt(position(age),span,span)-age)<.001,'Hover inverse '+age)
      speed=delta
    }
    for(const t of [15000,30000,120000])if(t<span)
      assert(Math.abs((position(t)-position(t-1))/(position(t+1)-position(t))-1)<.0001,'Velocity jump '+t)
  }
  const warm=[]
  for(let i=0;i<6;i++){
    eccGraphs.push(warm,i?25:0,original-2500+i*500)
    eccGraphs.paint(svg,warm,100)
    const path=svg.lastElementChild.getAttribute('d')
    assert(path.startsWith('M0 ')&&path.endsWith('H159'),'First readings fill width '+path)
  }
  eccGraphs.paint(svg,warm,null,warm.slice())
  const incoming=svg.querySelector('[data-lane="in"]').getBBox(),outgoing=svg.querySelector('[data-lane="out"]').getBBox()
  assert(incoming.width===159&&outgoing.width===159&&incoming.y+incoming.height<outgoing.y,'Overlapping header lanes')
  const inkAt=(canvas,fraction)=>{
    const x=Math.round((canvas.width-1)*fraction)
    const pixels=canvas.getContext('2d').getImageData(x,0,1,canvas.height).data
    for(let i=3;i<pixels.length;i+=4)if(pixels[i]>150)return true
    return false
  }
  sample(0)
  const opened=performance.now()
  eccPerformance.mount(root)
  // Count the whole wait, including graphics startup and every board callback.
  // Pixel probes below are deliberately outside this first paint measurement.
  while(!metrics.some(m=>m.msg.startsWith('Rendered performance charts'))){
    assert(performance.now()-opened<2500,'First graph paint never completed')
    await raf()
  }
  const firstBoardMs=performance.now()-opened
  const charts=()=>[...root.querySelectorAll('canvas[role=img]')]
  assert(charts().length===5,'Expected five initial host charts')
  assert(charts()[0].getAttribute('aria-label').includes('62 °C'),'Missing CPU temperature')
  assert(root.querySelector('.pf-gpu .pf-vram').textContent==='VRAM 2 / 8 GiB','Missing GPU memory')
  for(const canvas of charts()){
    for(const f of [.01,.5,.99])assert(inkAt(canvas,f),'First reading must span chart '+canvas.getAttribute('aria-label')+' at '+f)
  }
  const samples=[]
  for(let i=-3700;i<=0;i++){
    sample(i)
    eccGraphs.push(samples,i===-3?null:20,original+500*i)
  }
  assert(samples.length===1200,'Bounded sparkline')
  window.paintPlots=()=>eccGraphs.paint(svg,samples,100)
  paintPlots()
  assert(svg.lastElementChild.getAttribute('d').split('M').length===3,'Break missing samples')
  eccPerformance.mount(root)
  await settle()
  const active=()=>root.querySelector('.pf-range button[aria-pressed=true]').textContent
  const check=n=>{
    const list=charts()
    assert(list.length===n&&list.every(el=>el.width>100&&el.height>40&&el.getAnimations().length===1),'Unexpected active curves '+n+' '+JSON.stringify(list.map(el=>[el.width,el.height,el.getAnimations().length]))+JSON.stringify(metrics.slice(-3)))
    return list[0]
  }
  assert(active()==='10m','Default history')
  const first=check(5)
  function verifyScale(minutes,preview=false){
    const gpu=charts()[2],track=gpu.parentElement
    const {left,top,width}=track.getBoundingClientRect()
    const peaks=[[30000,95],[120000,80]]
    if(minutes===30)peaks.push([960000,88])
    for(const [age,reading] of peaks){
      const fraction=1-eccGraphs.ageFraction(age,minutes*60000,minutes*60000,preview)
      const x=Math.round((gpu.width-1)*fraction)
      const pixels=gpu.getContext('2d').getImageData(x-2,0,5,Math.floor(gpu.height*.4)).data
      assert(pixels.some((v,i)=>i%4===3&&v>150),'Misplaced GPU spike at '+age+'ms in '+minutes+'m')
      track.dispatchEvent(new PointerEvent('pointermove',{clientX:left+fraction*width,clientY:top+20}))
      const tip=track.parentElement.querySelector('output')
      assert(tip.textContent.includes('47 °C')&&tip.textContent.includes('VRAM 2 / 8 GiB'),'Missing combined GPU history')
      assert(!tip.hidden&&tip.textContent.includes(reading+'%')&&/\d\d:\d\d:\d\d\.\d{3}/.test(tip.textContent),'Wrong hover reading '+tip.textContent+' for '+age+'ms in '+minutes+'m')
      track.dispatchEvent(new PointerEvent('pointerleave'))
    }
  }
  verifyScale(10)
  {
    const network=root.querySelector('.pf-network')
    const [inbound,outbound]=network.querySelectorAll('.pf-key>span')
    assert(inbound.textContent==='↓ In 1 MiB/s'&&outbound.textContent==='↑ Out 1 MiB/s','Equal inbound and outbound legend')
    const canvas=network.querySelector('canvas[role=img]')
    const pixels=canvas.getContext('2d').getImageData(Math.floor(canvas.width/2),0,1,canvas.height).data
    const incoming=[],outgoing=[]
    for(let y=0;y<canvas.height;y++){
      const i=4*y
      if(pixels[i+3]<150)continue
      if(pixels[i]<pixels[i+1])incoming.push(y)
      else outgoing.push(y)
    }
    assert(incoming.length&&outgoing.length&&incoming.at(-1)+canvas.height*.25<outgoing[0],
      'Equal network rates must produce distinct cyan and violet strokes in separate lanes')
    assert(network.scrollWidth<=network.clientWidth+1,'Network card overflow')
  }
  assert(root.querySelector('.pf-summary').textContent==='Min 25% · Avg 50% · Max 75%',root.querySelector('.pf-summary').textContent)
  // Compare the projected end of this sample interval with the position
  // the next redraw will use, including both sides of every strip edge.
  function verifyMotion(minutes,preview){
    const canvas=charts()[0],horizon=minutes*60000,span=horizon-500
    const layers=[...canvas.parentElement.querySelectorAll('canvas:not([hidden])')]
    assert(layers.length>1&&layers.length<=5&&layers.reduce((sum,l)=>sum+l.width,0)<=canvas.width*2,'Bounded animation layers')
    let edge=1
    for(const [i,layer] of layers.entries()){
      const width=layer.width/canvas.width
      const left=i?edge-width:parseFloat(getComputedStyle(layer).clipPath.match(/([\d.]+)%\)$/)[1])/100
      const transform=layer.getAnimations()[0].effect.getKeyframes().at(-1).transform
      const [,shift,scale]=transform.match(/translate3d\(([-.\d]+)%.*scaleX\(([.\d]+)\)/)
      for(const x of [left,(edge+left)/2,edge]){
        const origin=i?left:0
        const projected=origin+(x-origin)*Number(scale)+width*Number(shift)/100
        const age=eccGraphs.ageAt(1-x,span,horizon,preview)
        const expected=1-eccGraphs.ageFraction(age+500,horizon,horizon,preview)
        assert(Math.abs(projected-expected)<.0005,'Redraw jump at '+x+' in strip '+i)
      }
      edge=left
    }
    return layers
  }
  const layers=verifyMotion(10,false)
  const offset=(el,i)=>{
    const m=new DOMMatrix(getComputedStyle(el).transform)
    return m.m41+(m.m11-1)*parseFloat(getComputedStyle(el).width)
  }
  // Re-prime the sparkline after the pixel reads. On software rasterizers
  // those synchronous reads can exhaust the original 500 ms animation.
  eccGraphs.paint(svg,samples.slice(),100)
  const prior=layers.map(offset),spark=getComputedStyle(svg.lastElementChild).d
  await settle()
  const movement=layers.map((el,i)=>prior[i]-offset(el,i))
  assert(movement.every((d,i)=>d>0&&(!i||d<movement[i-1])),'Inter-sample travel by age '+movement)
  assert(getComputedStyle(svg.lastElementChild).d!==spark,'Missing sparkline motion')
  const click=text=>[...root.querySelectorAll('button')].find(b=>b.textContent===text).click()
  click('Pause');await settle()
  assert(first.getAnimations().length===0,'Pause')
  click('Resume');await settle()
  check(5)
  root.querySelector('.pf-network').click();await settle()
  assert(!root.querySelector('.pf-curves').getAnimations({subtree:true}).some(a=>a.effect.target.matches('canvas')),'Background chart animation behind detail')
  assert(root.querySelectorAll('.pf-stats').length===2&&root.querySelector('.pf-stats').textContent.includes('Samples 3'),'30m detail statistics')
  click('Close');click('Servers');await settle()
  check(5)
  click('AI Metrics');await settle()
  check(3)
  click('30m');await settle()
  assert(active()==='30m','Long range')
  click('Host');await settle()
  verifyScale(30)
  click('Preview curve');await settle()
  verifyMotion(30,true)
  click('Pause');await settle()
  verifyScale(30,true)
  click('Preview curve');click('Resume');await settle()
  verifyScale(30)
  click('1m');await settle()
  assert(active()==='1m','Short range')
  check(5)
  root.hidden=true
  sample(1);await settle()
  root.hidden=false
  eccPerformance.mount(root);await settle()
  assert(first!==check(5)&&root.querySelector('.pf-key>span').textContent==='75%','Resume hidden panel')
  const preview=Array.from({length:54},()=>50)
  eccGraphs.paint(svg,preview,100)
  assert(svg.lastElementChild.getAttribute('d').startsWith('M0 '),'Preview normalization')
  assert(!metrics.some(m=>m.level==='ERROR'),'Chart error')
  const before=metrics.length
  eccPerformance.sample({host:{cpu:99}})
  assert(metrics.slice(before).some(m=>m.level==='ERROR'&&/sample time/i.test(m.msg)),'Missing timestamp error')
  for(const level of ['DEBUG','CONTEXT','PERF'])assert(metrics.some(m=>m.level===level),'Missing graph diagnostic '+level)
  const timings=metrics.filter(m=>m.level==='PERF')
  assert(timings.every(m=>Number.isFinite(m.ms)&&m.ms>=0),'Missing performance duration')
  return {passed:'Full-width first samples, compressed 10m/30m peaks and hover, network lanes, rolling bounds, gaps, statistics, compositor motion, pause/resume, detail, servers, AI, ranges, hidden panel, preview',
    firstBoardMs:+firstBoardMs.toFixed(2),pagePaintMs:performance.getEntriesByType('paint')[0]?.startTime,
    openedMs:+opened.toFixed(2),renderMs:timings.filter(m=>m.msg.startsWith('Rendered')).map(m=>Number(m.ms.toFixed(2))),
    timings:timings.map(m=>[m.msg,+m.ms.toFixed(2)])}
}
run().catch(e=>{console.error(e);child.kill();process.exitCode=1}).finally(async()=>{
  if(child.exitCode===null&&child.signalCode===null)await new Promise(resolve=>child.once('exit',resolve))
  fs.rmSync(tmp,{recursive:true,force:true,maxRetries:5,retryDelay:100})
})
