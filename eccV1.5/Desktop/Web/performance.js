'use strict'
;globalThis.eccScriptTrace?.('start','performance.js');
// Build paths only on a data update. Browser animations move the existing
// curves between readings without resampling or measuring layout per frame.
window.eccGraphs=(()=>{
  const windowMs=600000,stale=6000,drawn=new WeakMap(),motion=new WeakMap()
  const media=window.matchMedia?.('(prefers-reduced-motion: reduce)')
  const reduced={
    get matches(){return media?.matches||!!document.documentElement?.classList?.contains('reduce-motion')},
    addEventListener(type,fn){
      media?.addEventListener?.(type,fn)
      window.addEventListener?.('ecc-motion-change',fn)
    }
  }
  const log=(level,msg,ms)=>window.eccDiagnostic?.(level,'Performance',msg,ms)
  function scroll(layer,shift,scale,duration){
    motion.get(layer)?.cancel()
    motion.delete(layer)
    if(duration<=0||document.hidden||reduced.matches||!layer.animate)return
    const animation=layer.animate(
      [{transform:'translate3d(0,0,0) scaleX(1)'},{transform:'translate3d('+(100*shift)+'%,0,0) scaleX('+scale+')'}],
      {duration,easing:'linear',fill:'forwards'})
    motion.set(layer,animation)
  }
  function push(samples,value,time=Date.now()){
    if(!Number.isFinite(time))return
    if(time<samples.at(-1)?.time)samples.length=0
    if(time===samples.at(-1)?.time)samples.pop()
    samples.push({time,value:Number.isFinite(value)?value:null})
    while(samples.length>1200||samples[0].time<=time-windowMs)samples.shift()
  }
  // Fraction of each chart measured from its right edge. Renormalize
  // the populated portion during warm-up, keeping the last reading at Now.
  // A sample slows continuously as it ages. Keep the same time constant
  // across ranges so zooming never introduces a new speed threshold.
  const focusMs=30000
  // The proposed curve passes through the review points exactly. Shared
  // tangents (per second) keep speed positive and decreasing across joins.
  const knots=[[0,0,.0078],[60,.35,.0037],[180,.6,.0011],[600,.85,.00022],[1800,1,.00004]]
  function proposed(ms){
    const t=ms/1000
    if(t>=1800)return 1+.04*Math.log1p((t-1800)/1000)
    const i=t<60?0:t<180?1:t<600?2:3
    const [a,start,left]=knots[i],[b,end,right]=knots[i+1]
    const width=b-a,u=(t-a)/width,v=1-u
    return start+(end-start)*u*u*(3-2*u)+width*u*v*(left*v-right*u)
  }
  const weight=(ms,preview=false)=>preview?proposed(ms):Math.log1p(ms/focusMs)
  function ageFraction(ageMs,spanMs=windowMs,range=windowMs,preview=false){
    const span=Math.min(range,spanMs)
    return span>0?weight(Math.min(span,Math.max(0,ageMs)),preview)/weight(span,preview):0
  }
  function ageAt(fraction,span,range=windowMs,preview=false){
    const width=Math.min(span,range)
    if(!preview)return focusMs*Math.expm1(fraction*weight(width))
    if(fraction<=0||fraction>=1)return fraction<=0?0:width
    const target=fraction*proposed(width)
    let lo=0,hi=width
    // Only labels, strip boundaries and the pointer need an inverse.
    for(let i=0;i<34;i++){
      const mid=(lo+hi)/2
      if(proposed(mid)<target)lo=mid
      else hi=mid
    }
    return (lo+hi)/2
  }
  function createLanes(svg,dual){
    const area=svg.firstElementChild,stroke=svg.lastElementChild
    function path(source){
      const node=document.createElementNS(svg.namespaceURI,'path')
      for(const attr of source.attributes)if(!['points','d','data-lane'].includes(attr.name))node.setAttribute(attr.name,attr.value)
      return node
    }
    const lanes=(dual?['in','out']:['']).map(name=>{
      const fill=path(area),line=path(stroke)
      if(name){
        const color=name==='in'?'var(--cyan,#23eeff)':'var(--violet,#ce81ff)'
        fill.setAttribute('fill',color)
        line.setAttribute('stroke',color)
        line.setAttribute('stroke-width','1.5')
        line.setAttribute('data-lane',name)
      }
      return {fill,line}
    })
    svg.replaceChildren(...lanes.flatMap(l=>[l.fill,l.line]))
    return lanes
  }
  function morph(node,from,to,ms){
    motion.get(node)?.cancel()
    motion.delete(node)
    node.setAttribute('d',from)
    if(!ms||!from||from===to||!node.animate||reduced.matches)return
    motion.set(node,node.animate([{d:'path("'+from+'")'},{d:'path("'+to+'")'}],
      {duration:ms,easing:'linear',fill:'forwards'}))
  }
  // Project only the endpoints and time-ordered extrema of each horizontal
  // pixel column. The browser interpolates the two matching path shapes.
  function drawLane(lane,samples,limit,now,span,step,base,height){
    const preview=typeof samples.at(-1)==='number'
    const value=i=>preview?samples[i]:samples[i].value
    const age=i=>preview?(samples.length-1-i)*1000:now-samples[i].time
    const y=i=>Math.round(100*(base-height*Math.min(1,Math.max(0,value(i)/limit))))/100
    if(!span&&samples.length&&Number.isFinite(value(samples.length-1))){
      const flat='M0 '+y(samples.length-1)+'H159'
      morph(lane.line,flat)
      morph(lane.fill,flat+'V'+base+'H0Z')
      return
    }
    const frames=[0,step].map(dt=>({dt,stroke:[],fill:[]}))
    let last,first,bucket=-1,low,high,emitted
    function emit(i){
      if(i===emitted)return
      const h=y(i),a=age(i)
      for(const f of frames){
        const x=Math.round(159000*(1-ageFraction(a+f.dt,span+f.dt)))/1000
        const point=(first==null?'M':'L')+x+' '+h
        f.stroke.push(point)
        f.fill.push(point)
        if(first==null)f.firstX=x
      }
      first??=i
      emitted=i
    }
    function flush(){
      if(bucket<0)return
      emit(Math.min(low,high))
      emit(Math.max(low,high))
      bucket=-1
    }
    function close(){
      if(last==null)return
      flush()
      emit(last)
      for(const f of frames){
        // Hold the current reading to the right edge until the next sample.
        const tail=last===samples.length-1?'H159':last===first?'h.1':''
        f.stroke.push(tail)
        f.fill.push(tail+'V'+base+'H'+f.firstX+'Z')
      }
      first=last=null
    }
    for(let i=0;i<samples.length;i++){
      const v=value(i),a=age(i)
      if(!Number.isFinite(v)||a>windowMs){close();continue}
      if(last!=null&&age(last)-a>=stale)close()
      const column=Math.min(158,Math.floor(159*(1-ageFraction(a,span))))
      if(column!==bucket){
        flush()
        bucket=column
        low=high=i
        if(last==null)emit(i)
      }else{
        if(v<value(low))low=i
        if(v>value(high))high=i
      }
      last=i
    }
    close()
    for(const [path,key] of [[lane.line,'stroke'],[lane.fill,'fill']])
      morph(path,frames[0][key].join(''),frames[1][key].join(''),step)
  }
  let lastLog=-Infinity,slowest=0,reported=false
  function paint(svg,samples,scale,outSamples){
    if(document.hidden||svg.closest('[hidden]')||svg.closest('body.pf-active header #metrics'))return
    const before=performance.now()
    try{
      const end=samples.at(-1),outEnd=outSamples?.at(-1)
      const previous=drawn.get(svg)
      const sets=outSamples?[samples,outSamples]:[samples]
      const preview=typeof end==='number'||typeof outEnd==='number'
      if(!preview&&previous?.samples===samples&&previous.end===end&&previous.outSamples===outSamples&&previous.outEnd===outEnd)return
      const lanes=previous?.lanes.length===sets.length?previous.lanes:createLanes(svg,!!outSamples)
      const wall=Date.now()
      const now=preview?wall:Math.max(end?.time||0,outEnd?.time||0)
      let span=0,limit=scale||.01
      for(const rows of sets){
        if(!rows.length)continue
        // Hardware may take several samples to appear. Initial missing
        // readings should not reserve blank space before the first value.
        const first=preview?0:rows.findIndex(p=>Number.isFinite(p.value))
        if(first<0)continue
        span=Math.max(span,preview?(rows.length-1)*1000:now-rows[first].time)
        if(!scale)for(const p of rows)limit=Math.max(limit,(preview?p:p.value)||0)
      }
      const step=preview?1000:wall-now<stale?500:0
      for(let i=0;i<sets.length;i++)drawLane(lanes[i],sets[i],limit,now,span,step,outSamples?44+50*i:96,outSamples?37:90)
      drawn.set(svg,{samples,end,outSamples,outEnd,lanes})
      slowest=Math.max(slowest,performance.now()-before)
      if(before-lastLog>=30000){
        log('PERF','Slowest ten-minute sparkline refresh since the previous report',slowest)
        lastLog=before;slowest=0
      }
    }catch{
      if(!reported)log('ERROR','A metric trace could not be drawn. Collection continues.')
      reported=true
    }
  }
  function restartPlots(){
    document.querySelectorAll('svg.plot').forEach(svg=>{
      const item=drawn.get(svg)
      if(!item)return
      item.end=Symbol('resume')
      for(const {fill,line} of item.lanes){
        motion.get(fill)?.cancel()
        motion.get(line)?.cancel()
      }
    })
    if(!document.hidden&&typeof paintPlots==='function')paintPlots()
  }
  document.addEventListener('visibilitychange',restartPlots)
  reduced.addEventListener?.('change',restartPlots)
  return {push,paint,scroll,ageFraction,ageAt,weight,reduced,restartPlots}
})()
window.eccPerformance=(()=>{
  // Use timestamps and explicit missing readings. Never interpolate across a restart or sampler outage.
  const history=[],gap=6000,retention=30*60000
  const cyan='var(--cyan,#23eeff)',violet='var(--violet,#ce81ff)',mint='var(--palette-good,#34f2a0)',gold='var(--palette-warn,#ffc65d)',blue='var(--palette-info,#78adff)',pink='var(--palette-error,#ff8dce)'
  const colors=new Map()
  function canvasColor(token){
    if(!colors.has(token)){
      const [,name,fallback]=token.match(/^var\(([^,]+),([^)]+)\)$/)
      colors.set(token,getComputedStyle(document.documentElement).getPropertyValue(name).trim()||fallback)
    }
    return colors.get(token)
  }
  const valid=Number.isFinite
  const hardwareLimit=20000
  const positive=n=>valid(n)&&n>0?n:null
  const nonnegative=n=>valid(n)&&n>=0?n:null
  // Native hardware probes have a longer lifetime than the host feed. Keep
  // Windows CPU, physical memory, network and volume counters independent.
  function hardwareState(h,elapsed=0){
    if(h.hardwareStatus==='Stale'||valid(h.hardwareAgeMs)&&h.hardwareAgeMs+elapsed>hardwareLimit)return 'Stale'
    if(h.hardwareStatus==='Unavailable'||h.hardwareAgeMs!==undefined&&nonnegative(h.hardwareAgeMs)===null)return 'Unavailable'
    return 'Fresh'
  }
  const cpuExpired=(h,elapsed=0)=>h.cpuTempStatus==='Stale'||valid(h.cpuTempAgeMs)&&h.cpuTempAgeMs+elapsed>hardwareLimit
  function diskReading(d,fresh){
    if(!d)return null
    const total=positive(d.total)
    return {...d,busType:fresh?d.busType:null,mediaType:fresh?d.mediaType:null,total,
      free:total&&d.free>total?null:nonnegative(d.free),busy:nonnegative(d.busy),read:nonnegative(d.read),write:nonnegative(d.write)}
  }
  function hardwareReading(h={},elapsed=0){
    const state=hardwareState(h,elapsed),fresh=state==='Fresh'
    const staleCpu=state==='Stale'||cpuExpired(h,elapsed)
    const cpuOk=fresh&&!staleCpu&&(!h.cpuTempStatus||h.cpuTempStatus==='Ready')&&
      (h.cpuTempAgeMs===undefined||nonnegative(h.cpuTempAgeMs)!==null)
    const vramTotal=fresh?positive(h.vramTotal):null
    const cpuTemp=cpuOk&&h.cpuTemp<150?positive(h.cpuTemp):null
    return {...h,hardwareStatus:state,cpuTempStatus:staleCpu?'Stale':!cpuTemp&&h.cpuTempStatus==='Ready'?'Unavailable':h.cpuTempStatus,
      cpuTemp,cpuName:fresh?h.cpuName:null,
      ramType:fresh?h.ramType:null,ramSpeedMts:fresh&&h.ramSpeedMts<65535?positive(h.ramSpeedMts):null,
      ramSpeedSource:fresh?h.ramSpeedSource:null,ramTimings:fresh?sensorName(h.ramTimings)||null:null,
      ramTotal:positive(h.ramTotal),gpu:fresh&&h.gpu<=100?nonnegative(h.gpu):null,gpuTemp:fresh&&h.gpuTemp<150?positive(h.gpuTemp):null,
      gpuName:fresh?h.gpuName:null,gpuClockMhz:fresh?positive(h.gpuClockMhz):null,
      vram:fresh&&(h.vramTotal==null||vramTotal&&h.vram<=vramTotal)?nonnegative(h.vram):null,vramTotal,
      vramClockMhz:fresh?positive(h.vramClockMhz):null}
  }
  // The header hands its immutable host and selected disk to this board.
  // Reuse those objects until a sensor expires, even with new server rows.
  const normalizedHosts=new WeakSet()
  function normalizeSample(point,elapsed=0){
    const original=point.host||{}
    const reuse=normalizedHosts.has(original)&&original.hardwareStatus===hardwareState(original,elapsed)&&
      (!valid(original.cpuTemp)||!cpuExpired(original,elapsed))
    const host=reuse?original:hardwareReading(original,elapsed)
    const fresh=host.hardwareStatus==='Fresh'
    if(!reuse){
      host.disks=(host.disks||[]).filter(Boolean).map(d=>diskReading(d,fresh))
      normalizedHosts.add(host)
    }
    const disk=reuse&&host.disks.includes(point.disk)?point.disk:diskReading(point.disk,fresh)
    const servers=point.servers?.map(s=>s.diskAccessDenied===true?{...s,read:null,write:null}:s)
    return {...point,host,disk,servers}
  }
  function elapsedHardware(point,elapsed){
    const h=point.host
    if(h.hardwareStatus===hardwareState(h,elapsed)&&(!valid(h.cpuTemp)||!cpuExpired(h,elapsed)))return point
    return normalizeSample(point,elapsed)
  }
  const fmt=(n,unit='')=>valid(n)?String(+n.toFixed(n<1?2:1))+unit:'—'
  const text=(node,value)=>{if(node.textContent!==value)node.textContent=value}
  const log=(level,msg,ms)=>window.eccDiagnostic?.(level,'Performance',msg,ms)
  const time=new Intl.DateTimeFormat(undefined,{hour:'2-digit',minute:'2-digit',second:'2-digit',hourCycle:'h23'})
  function make(parent,tag,cls,label){
    const node=document.createElement(tag)
    if(cls)node.className=cls
    if(label!==undefined)node.textContent=label
    parent.append(node)
    return node
  }
  function button(parent,label,click){
    const b=make(parent,'button','',label)
    b.type='button';b.onclick=click
    return b
  }
  const latest=()=>history[history.length-1]
  let lastCapture,lastTiming=0,lastInput
  let root,tab,prefix,range=10,curves=[],frame=0,timer,live,choice,details,strip,footer,observer,signature
  let resizeTimer,hostPaint,resizePending=false
  let paused=null
  let proposedCurve=false,drivePicker,localDrive='',playersButton,activeBoard=false
  let driveChangePending=false
  const hostOnly=()=>root?.dataset.hostOnly==='true'
  const hardware=(value,unit,missing)=>valid(value)&&value>0?fmt(value,unit):missing+' unavailable'
  const sensorName=value=>typeof value==='string'&&!/^(?:unknown|unspecified|n\/a|unavailable|—)?$/i.test(value.trim())?value.trim():''
  function diskLabel(r){
    const bus=sensorName(r.busType),media=sensorName(r.mediaType)
    return [r.drive||'Disk',!bus&&!media?'Interface and media unavailable':
      (bus||'Interface unavailable')+' '+(media||'media unavailable'),valid(r.busy)?fmt(r.busy,'% busy'):'Activity unavailable',
      valid(r.free)?fmt(r.free,' GiB free'):'Free space unavailable',
      hardware(r.total,' GiB total','Capacity')].join(' · ')
  }
  const primary=new Map()
  function settleCharts(){
    clearTimeout(resizeTimer)
    resizeTimer=setTimeout(()=>{
      if(root&&!root.hidden&&!document.hidden)queue()
    },110)
  }
  const host=[
    ['CPU','cpu',cyan,'cpu','%',100,r=>[sensorName(r.cpuName)||'CPU model unavailable',
      r.cpuTempStatus==='Stale'?'Temp stale':valid(r.cpuTemp)?'Temp fresh':'Temp unavailable'].join(' · ')],
    ['RAM','ram',violet,'ram',' GiB','ramTotal',r=>[sensorName(r.ramType)||'Type unavailable',
      r.ramSpeedSource==='Mixed'?'Mixed speeds':hardware(r.ramSpeedMts,' MT/s','Data rate')+(r.ramSpeedSource==='Rated'?' rated':''),
      sensorName(r.ramTimings)?'CL '+r.ramTimings:'Timings unavailable',hardware(r.ramTotal,' GiB usable','Capacity')].join(' · ')],
    ['GPU','gpu',blue,'gpu','%',100,r=>r.hardwareStatus==='Stale'?'Sensor data stale · VRAM unavailable':
      [sensorName(r.gpuName)||'GPU model unavailable',hardware(r.gpuClockMhz,' MHz core','Core clock'),
        'VRAM '+hardware(r.vramClockMhz,' MHz','Clock'),valid(r.gpuTemp)?'':'Temperature unavailable'].filter(Boolean).join(' · ')],
    ['Network','net',cyan,'networkIn',' MiB/s',null,null,['networkOut',violet,'↓ In','↑ Out']],
    ['Disk','disk',cyan,'read',' MiB/s',null,diskLabel,['write',violet,'R','W']]
  ]
  const server=[
    ['Server CPU','cpu',cyan,'cpu','%',100],
    ['Server RAM','ram',violet,'ram',' GiB'],
    ['Drive read','disk',blue,'read',' MiB/s'],
    ['Drive write','disk',gold,'write',' MiB/s'],
    ['Players','people',mint,'players','',null,()=> 'Refresh in Players · valid for 30s']
  ]
  const ai=[
    ['Request time','clock',mint,'requestMs',' ms',null,r=>'First text  '+fmt(r.firstTextMs,' ms')],
    ['Prompt','editor',blue,'promptTokens',' tokens',null,r=>'Cache read / write  '+fmt(r.cacheReadTokens)+' / '+fmt(r.cacheWriteTokens)],
    ['Output','terminal',violet,'outputTokens',' tokens',null,r=>'API calls  '+fmt(r.apiCalls)]
  ]
  let detail=null,sensorPanel
  function sensors(){
    if(sensorPanel||window.eccLan)return
    const dialog=make(document.body,'dialog','pf-sensors')
    dialog.setAttribute('aria-label','CPU sensor diagnostics')
    make(dialog,'h2','','CPU sensor diagnostics')
    const summary=make(dialog,'p'),status=make(dialog,'p')
    make(dialog,'p','','Install the bundled PawnIO driver only if required. ECC checks its hash and signature before requesting Windows administrator permission. A restart may be required.')
    const bar=make(dialog,'div','pf-bar')
    button(bar,'Close',()=>dialog.close())
    const install=button(bar,'Install PawnIO…',()=>{
      install.disabled=true
      log('CONTEXT','Requested bundled CPU driver setup')
      window.chrome.webview.postMessage('performance.sensors')
    })
    sensorPanel=()=>{
      const p=latest(),elapsed=p&&Date.now()-p.time,fresh=p&&elapsed<gap,h=fresh?elapsedHardware(p,elapsed).host:null
      const age=h?.cpuTempAgeMs??h?.hardwareAgeMs
      text(summary,[fmt(h?.cpuTemp,' °C'),h?.cpuTempSource||'No temperature source',h?.cpuTempStatus||'Unavailable',
        valid(age)?fmt(age+elapsed,' ms old'):'Age unavailable',h?.cpuDetail].filter(Boolean).join(' · '))
      text(status,fresh?p.sensorStatus||'Setup unavailable':'Waiting for current sensor status')
      install.disabled=!fresh||!p.sensorEnabled||p.sensorBusy
    }
    sensorPanel()
    const refresh=setInterval(sensorPanel,1000)
    dialog.onclose=()=>{clearInterval(refresh);sensorPanel=null;dialog.remove()}
    dialog.showModal()
  }
  function closeDetail(){
    if(!detail)return
    const {dialog,curve}=detail
    detail=null
    curve.stop()
    observer.unobserve(curve.box)
    dialog.close()
    dialog.remove()
    hostPaint=null
    log('DEBUG','Closed graph detail and released its resize subscription')
    queue()
  }
  function openDetail(def){
    if(detail)return
    const dialog=make(root,'dialog','pf-detail')
    try{
      dialog.setAttribute('aria-label',def[0]+' history')
      const bar=make(dialog,'div','pf-bar')
      make(bar,'strong','',(tab==='Servers'?choice.selectedOptions[0]?.textContent||tab:tab)+' · Last 30 minutes')
      button(bar,'Close',closeDetail)
      const curve=chart(dialog,def,true)
      const [, ,ink,key,unit,,,pair]=def
      function stats(field,color,label,unit=def[4]){
        const line=make(dialog,'div','pf-stats')
        line.style.color=color
        return rows=>{
          let min=Infinity,max=-Infinity,sum=0,n=0
          for(const row of rows){
            const value=row[field]
            if(!valid(value))continue
            min=Math.min(min,value);max=Math.max(max,value);sum+=value;n++
          }
          text(line,label+' · Min '+fmt(min,unit)+' · Average '+fmt(sum/n,unit)+' · Peak '+fmt(max,unit)+' · Samples '+n)
        }
      }
      const summaries=[stats(key,ink,pair?pair[2]:def[0])]
      if(pair)summaries.push(stats(pair[0],pair[1],pair[3]))
      if(def===host[0]||def===host[2])summaries.push(stats(key+'Temp',gold,'Temperature',' °C'))
      if(def===host[2])summaries.push(stats('vram',pink,'VRAM',' GiB'))
      detail={dialog,curve,summaries}
      dialog.oncancel=e=>{e.preventDefault();closeDetail()}
      dialog.showModal()
      for(const c of curves)c.stop()
      observer.observe(curve.box)
      log('CONTEXT','Opened 30-minute '+def[0]+' history in '+tab)
    }catch{
      closeDetail()
      dialog.remove()
      log('ERROR','Could not open performance history')
    }
  }
  // Each render builds a fresh rows array shared across its charts. Different
  // first valid readings can give a chart its own time scale.
  const timeAxes=new WeakMap()
  function chart(parent,def,expanded=false){
    const [title,icon,color,key,unit,scale,extra,second]=def
    const network=key==='networkIn'
    const card=make(parent,'article','pf-card')
    if(network){
      card.classList.add('pf-network')
      card.style.setProperty('--out',second[1])
    }
    if(!expanded){
      card.tabIndex=0
      card.setAttribute('role','button')
      card.setAttribute('aria-haspopup','dialog')
      card.dataset.tip='Open 30-minute '+title+' history'
      card.onclick=()=>openDetail(def)
      if(key==='cpu'&&tab==='Host'&&!hostOnly()&&!window.eccLan){
        card.dataset.tip+=' · Double-click for sensor setup'
        card.onclick=()=>{
          if(card.pending){clearTimeout(card.pending);card.pending=null;sensors();return}
          card.pending=setTimeout(()=>{card.pending=null;if(card.isConnected&&tab==='Host'&&!root.hidden)openDetail(def)},300)
        }
      }
      card.onkeydown=e=>{
        if(e.key==='Enter'||e.key===' '){e.preventDefault();if(!e.repeat)openDetail(def)}
      }
    }
    card.style.setProperty('--ink',color)
    const h=make(card,'h3','',title)
    h.insertAdjacentHTML('afterbegin',ico(icon))
    const gpu=def===host[2],thermal=gpu||def===host[0]
    if(gpu)card.classList.add('pf-gpu')
    const legend=make(h,'span','pf-key'),value=make(legend,'span')
    const temperature=thermal&&make(legend,'span','pf-temp')
    if(thermal)temperature.style.color=gold
    const memory=gpu&&make(legend,'span','pf-vram')
    if(gpu)memory.style.color=pink
    const hasReading=r=>valid(r[key])||second&&valid(r[second[0]])||thermal&&valid(r[key+'Temp'])||gpu&&valid(r.vram)&&valid(r.vramTotal)&&r.vramTotal>0
    const vramLabel=r=>valid(r.vram)||valid(r.vramTotal)?'VRAM '+fmt(r.vram)+' / '+fmt(r.vramTotal,' GiB'):'VRAM unavailable'
    const other=second&&make(legend,'span')
    if(other)other.style.color=second[1]
    const box=make(card,'div','pf-chart'),track=make(box,'div','pf-track')
    const canvas=make(track,'canvas'),tip=make(box,'output')
    const topLabel=make(box,'span','pf-high')
    make(box,'span','pf-low','0')
    const sendLimit=network&&make(box,'span','pf-send-high')
    if(network)make(box,'span','pf-receive-low','0')
    const ago=make(box,'span','pf-ago'),mid=make(box,'span','pf-mid'),older=make(box,'span','pf-older')
    make(box,'span','pf-now','Now')
    const empty=make(box,'span','pf-empty','No readings')
    canvas.setAttribute('role','img')
    tip.hidden=true
    const note=make(card,'small')
    const summary=expanded===true?null:make(card,'small','pf-summary')
    const ctx=canvas.getContext('2d')
    let points=[],end,w,height,from=34,right=0,hover=null,span,horizon,motionStart
    const layers=[canvas],bands=[]
    const {ageFraction,ageAt,scroll,weight,reduced}=window.eccGraphs
    let preview=false
    function stop(){
      for(const layer of layers)scroll(layer,0,1,0)
      hover=null
      tip.hidden=true
    }
    // Animate cached bands on the compositor. Shared endpoints keep the
    // traces connected while older samples travel progressively less.
    function animateBands(duration,paintStrip){
      motionStart=performance.now()
      bands.length=0
      // Approximate only the half-second travel, never the data positions.
      // Use narrow backing stores for the extra strips. Combined they cost
      // less than one additional chart, regardless of the number of strips.
      // Linear interpolation error falls with the square of the strip count.
      // Five strips suffice at 30m, keeping travel error below 0.05% of width.
      const count=span&&duration?Math.min(canvas.width,Math.ceil(Math.sqrt(weight(span)*6))):1
      const nextWeight=weight(Math.min(horizon,span+duration),preview)
      const advance=x=>duration&&span?1-weight(ageAt(1-x,span,horizon,preview)+duration,preview)/nextWeight:x
      let nextRight=advance(1)
      for(let i=0;i<count;i++){
        if(!layers[i]){
          layers[i]=make(track,'canvas')
          layers[i].setAttribute('aria-hidden','true')
        }
        const layer=layers[i],x=Math.round(canvas.width*(1-(i+1)/count))
        const width=Math.round(canvas.width*(1-i/count))-x
        const left=x/canvas.width,right=(x+width)/canvas.width
        const nextLeft=advance(left)
        const scale=duration?(nextRight-nextLeft)/(right-left):1
        const shift=duration?nextLeft-left*scale:0
        bands.push({left,right,scale,shift,duration})
        layer.hidden=false
        layer.style.transformOrigin='0 0'
        layer.style.clipPath=i||count===1?'none':'inset(0 0 0 '+(left*100)+'%)'
        if(i){
          layer.style.left=left*100+'%'
          layer.style.width=(right-left)*100+'%'
          if(layer.width!==width)layer.width=width
          if(layer.height!==canvas.height)layer.height=canvas.height
          // Copying pixels from another canvas can synchronously wait for the
          // GPU. Replay the same vector paths translated into this narrow band.
          paintStrip(layer.getContext('2d'),x,width)
        }
        scroll(layer,i?(nextLeft-left)/(right-left):shift,scale,duration)
        nextRight=nextLeft
      }
      for(let i=bands.length;i<layers.length;i++){
        layers[i].hidden=true
        scroll(layers[i],0,1,0)
      }
    }
    const label=(row,k=key)=>fmt(row?.[k],unit)
    function inspect(){
      if(hover===null||!points.length||right<=from){tip.hidden=true;return}
      let pos=hover/(right-from)
      const elapsed=performance.now()-motionStart
      for(const band of bands){
        const pct=band.duration?Math.min(1,elapsed/band.duration):0
        const original=(pos-band.shift*pct)/(1+(band.scale-1)*pct)
        if(original>=band.left){pos=Math.min(1,original);break}
      }
      const t=end-ageAt(1-pos,span,horizon,preview)
      let lo=0,hi=points.length
      while(lo<hi){
        const mid=(lo+hi)>>1
        if(points[mid].time<t)lo=mid+1
        else hi=mid
      }
      const a=points[lo-1],b=points[lo]
      let best=!b||a&&t-a.time<b.time-t?a:b
      if(best&&(Math.abs(best.time-t)>Math.min(gap,Math.max(500,span*.025))||!hasReading(best)))best=null
      tip.hidden=!best
      if(best)text(tip,time.format(best.time)+'.'+String(Math.floor(best.time%1000)).padStart(3,'0')+(network?
        '\n'+second[2]+' '+label(best)+' · '+second[3]+' '+label(best,second[0]):
        ' · '+label(best)+(second?' / '+label(best,second[0]):'')+
        (thermal?' · '+fmt(best[key+'Temp'],' °C'):'')+(gpu?'\n'+vramLabel(best):'')))
    }
    track.onpointermove=e=>{hover=e.offsetX;inspect()}
    track.onpointerleave=()=>{hover=null;tip.hidden=true}
    // Reuse numeric columns across frames. Read each dynamic field once while
    // computing statistics, keeping the original rows for hover inspection.
    let primaryValues=new Float64Array(0),secondaryValues,temps,memoryPct
    function draw(rows,begin,now,dimensions){
      preview=expanded!=='profile'&&proposedCurve
      points=rows;horizon=now-begin
      end=rows.at(-1)?.time??now
      const start=rows.find(hasReading)?.time??end
      span=end-start
      const last=rows.at(-1)||{}
      if(temperature){
        const temp=last[key+'Temp']
        text(temperature,valid(temp)?fmt(temp,' °C'):'— °C')
      }
      if(memory)text(memory,vramLabel(last))
      const current=label(last)
      text(value,second?second[2]+' '+current:current)
      if(other)text(other,second[3]+' '+label(last,second[0]))
      canvas.setAttribute('aria-label',title+' '+value.textContent+(other?', '+other.textContent:'')+
        (thermal?', temperature '+(valid(last[key+'Temp'])?temperature.textContent:
          last.hardwareStatus==='Stale'||key==='cpu'&&last.cpuTempStatus==='Stale'?'stale':'unavailable'):'')+
        (gpu?', '+memory.textContent+(valid(last.vram)&&valid(last.vramTotal)?' plotted as percentage of capacity':''):''))
      let peak=0,count=0
      if(primaryValues.length<rows.length){
        const capacity=Math.max(rows.length,primaryValues.length*2)
        primaryValues=new Float64Array(capacity)
        if(second)secondaryValues=new Float64Array(capacity)
        if(thermal)temps=new Float64Array(capacity)
        if(gpu)memoryPct=new Float64Array(capacity)
      }
      function stats(field,values){
        let low=Infinity,high=-Infinity,sum=0,n=0
        for(let i=0;i<rows.length;i++){
          const v=rows[i][field]
          values[i]=valid(v)?v:NaN
          if(!valid(v))continue
          low=Math.min(low,v);high=Math.max(high,v);sum+=v;n++
        }
        peak=Math.max(peak,high);count+=n
        return n?'Min '+fmt(low,unit)+' · Avg '+fmt(sum/n,unit)+' · Max '+fmt(high,unit):'No samples'
      }
      const primary=stats(key,primaryValues),secondary=second&&stats(second[0],secondaryValues)
      if(thermal)for(let i=0;i<rows.length;i++){
        const row=rows[i],t=row[key+'Temp']
        temps[i]=valid(t)?t:NaN
        if(valid(t)){peak=Math.max(peak,t);count++}
        if(gpu){
          const pct=valid(row.vram)&&valid(row.vramTotal)&&row.vramTotal>0?100*row.vram/row.vramTotal:NaN
          memoryPct[i]=pct
          if(valid(pct)){peak=Math.max(peak,pct);count++}
        }
      }
      if(summary)text(summary,second?second[2]+' '+primary+'\n'+second[3]+' '+secondary:primary)
      const limit=Math.max(1,peak,typeof scale==='number'?scale:last[scale]||0)
      note.hidden=!extra
      if(extra)text(note,extra(last))
      ;[w,height]=dimensions
      if(!w||!height)return
      const dpr=Math.min(devicePixelRatio,2)
      const axis=fmt(limit)
      from=Math.max(34,axis.length*7+9);right=w-4
      const bottom=height-18,top=8
      if(right<=from||bottom<=top)return
      box.style.setProperty('--pf-axis',from+'px')
      const bw=Math.round((right-from)*dpr),bh=Math.round(height*dpr)
      if(canvas.width!==bw)canvas.width=bw
      if(canvas.height!==bh)canvas.height=bh
      function clear(c,width){
        c.setTransform(1,0,0,1,0,0)
        c.clearRect(0,0,width,bh)
      }
      text(topLabel,axis)
      if(network)text(sendLimit,axis)
      const ageLabel=ms=>ms<1000?'−'+Math.round(ms)+'ms':ms<60000?'−'+Math.round(ms/100)/10+'s':'−'+Math.round(ms/6000)/10+'m'
      text(ago,span?ageLabel(span):'')
      text(mid,span?ageLabel(ageAt(.5,span,horizon,preview)):'')
      text(older,span&&right-from>=260?ageLabel(ageAt(.75,span,horizon,preview)):'')
      empty.hidden=!!count
      if(!count){clear(ctx,bw);animateBands(0);inspect();return}
      let axisData=timeAxes.get(rows)
      if(!axisData||axisData.span!==span||axisData.horizon!==horizon||axisData.preview!==preview){
        const fractions=new Float64Array(rows.length)
        for(let i=0;i<rows.length;i++)fractions[i]=ageFraction(end-rows[i].time,span,horizon,preview)
        axisData={span,horizon,preview,fractions}
        timeAxes.set(rows,axisData)
      }
      const fractions=axisData.fractions,traces=[]
      function series(values,ink,ceiling=top,baseline=bottom){
        ink=canvasColor(ink)
        const path=new Path2D(),area=new Path2D()
        let prev=null,firstX,x,y
        function close(){
          if(!prev)return
          area.lineTo(x,baseline);area.lineTo(firstX,baseline);area.closePath()
          prev=null
        }
        // Only the painted trace is reduced. Keep both ends of each flat
        // run and preserve extrema in time order within each physical pixel.
        let bucket=-1,head,low,high,tail=-1
        const compact=rows.length>bw
        function emit(i){
          const r=rows[i]
          x=right-(right-from)*fractions[i]
          y=baseline-(baseline-ceiling)*Math.max(0,values[i])/limit
          if(!prev){firstX=span?x:from;path.moveTo(firstX,y);path.lineTo(x+.1,y);area.moveTo(firstX,y);area.lineTo(x,y)}
          else{path.lineTo(x,y);area.lineTo(x,y)}
          prev=r
        }
        function flush(){
          if(tail<0)return
          emit(head)
          const a=Math.min(low,high),b=Math.max(low,high)
          if(a!==head&&a!==tail)emit(a)
          if(b!==a&&b!==head&&b!==tail)emit(b)
          if(tail!==head)emit(tail)
          tail=-1
        }
        for(let i=0;i<rows.length;i++){
          const r=rows[i]
          if(!valid(values[i])){flush();close();continue}
          if(i>0&&(r.time-rows[i-1].time>=gap||r.identity!==rows[i-1].identity)){flush();close()}
          if(i>0&&i+1<rows.length&&values[i]===values[i-1]&&values[i]===values[i+1]&&
             r.identity===rows[i-1].identity&&r.identity===rows[i+1].identity&&
             r.time-rows[i-1].time<gap&&rows[i+1].time-r.time<gap)continue
          if(compact){
            const col=Math.floor(bw*(1-fractions[i]))
            if(tail<0||col!==bucket){flush();head=low=high=i;bucket=col}
            if(values[i]<values[low])low=i
            if(values[i]>values[high])high=i
            tail=i
            continue
          }
          emit(i)
        }
        flush()
        close()
        if(x!==undefined)traces.push({path,area,ink,ceiling,baseline,x,y,dot:valid(values[rows.length-1])})
      }
      function paintStrip(c,offset,width){
        clear(c,width)
        c.setTransform(dpr,0,0,dpr,-from*dpr-offset,0)
        c.lineWidth=1.75;c.lineJoin='round';c.lineCap='round'
        for(const {path,area,ink,ceiling,baseline,x,y,dot} of traces){
          const fill=c.createLinearGradient(0,ceiling,0,baseline)
          fill.addColorStop(0,ink);fill.addColorStop(1,'transparent')
          c.globalAlpha=.28;c.fillStyle=fill;c.fill(area);c.globalAlpha=1
          c.strokeStyle=ink;c.stroke(path)
          if(dot){c.fillStyle=ink;c.beginPath();c.arc(x,y,2.4,0,Math.PI*2);c.fill()}
        }
      }
      // Keep the same time and rate scales in both lanes, even for identical traces.
      if(network){
        const middle=(top+bottom)/2
        series(primaryValues,color,top,middle-7)
        series(secondaryValues,second[1],middle+7,bottom)
      }else{
        series(primaryValues,color)
        if(second)series(secondaryValues,second[1])
        if(rows.length&&thermal)series(temps,gold)
        if(rows.length&&gpu)series(memoryPct,pink)
      }
      paintStrip(ctx,0,bw)
      animateBands(reduced.matches||paused&&expanded!=='profile'||!span||!hasReading(last)?0:500,paintStrip)
      inspect()
    }
    return {draw,box,stop,size:[0,0]}
  }
  // Keep an hour of server counters without duplicating the larger host and AI snapshots.
  const sessions=new Map()
  function collectProfiles(point){
    if(!point.servers)return
    for(const key of sessions.keys())if(!point.servers?.some(s=>s.prefix===key))sessions.delete(key)
    for(const s of point.servers||[]){
      let list=sessions.get(s.prefix)
      if(!list){list=[];sessions.set(s.prefix,list)}
      if(point.time<list.at(-1)?.time)list.length=0
      if(point.time===list.at(-1)?.time)list.pop()
      const {cpu,ram,read,write,players,owned,pid,started,generation}=s
      list.push(s.online?{time:point.time,identity:generation||started||pid,cpu,ram,read,write,players,owned}:{time:point.time})
      while(list.length>7201||list[0].time<point.time-3600000)list.shift()
    }
    document.querySelector('.serverMetrics')?.refreshMetrics?.()
  }
  function openProfile(container,p){
    container.classList.add('serverMetrics')
    const bar=make(container,'div','pf-bar')
    make(bar,'strong','',p.profile||p.name)
    const status=make(container,'div','pf-strip'),grid=make(container,'div','pf-curves')
    const charts=[...server.slice(0,4),server[4].slice(0,5),['Processes','cpu',pink,'owned','']].map(d=>chart(grid,d,'profile'))
    const note=make(container,'small')
    const events=make(container,'details','metricEvents')
    const eventTitle=make(events,'summary'),eventList=make(events,'ol')
    let minutes=60,scheduled=false,lastPerf=0
    const ranges=[1,5,10,30,60]
    const buttons=ranges.map(m=>button(bar,m===60?'1 hour':m+'m',()=>{
      minutes=m
      log('DEBUG','Changed profile history to '+m+' minutes.')
      refresh()
    }))
    function refresh(){
      if(scheduled||document.hidden)return
      scheduled=true
      requestAnimationFrame(()=>{
        scheduled=false
        if(document.hidden||!container.isConnected||!container.clientWidth)return
        const start=performance.now()
        try{
          const end=Date.now(),begin=end-minutes*60000
          const list=sessions.get(p.prefix)||[]
          let i=list.length
          while(i>0&&list[i-1].time>=begin)i--
          const rows=list.slice(i)
          if(!rows.length||end-rows.at(-1).time>=gap)rows.push({time:end})
          const sizes=charts.map(c=>[c.box.clientWidth,c.box.clientHeight])
          buttons.forEach((b,j)=>b.setAttribute('aria-pressed',String(ranges[j]===minutes)))
          const current=latest()?.servers?.find(s=>s.prefix===p.prefix)
          const online=end-latest()?.time<gap?current?.online:null
          text(status,[p.prefix,online==null?'Awaiting status':online?'Running':'Offline',online&&current.pid?'PID '+current.pid:'',
            online&&current.started?'Uptime '+Math.floor(Math.max(0,end-current.started)/60000)+' min':'',p.setup?.priority?'Configured priority '+p.setup.priority:''].filter(Boolean).join(' · '))
          const changes=[]
          let last
          for(const item of rows){
            if(item.identity&&last?.identity&&item.identity!==last.identity)changes.push(time.format(item.time)+' · Server process changed')
            if(valid(item.players)&&valid(last?.players)&&item.players!==last.players)changes.push(time.format(item.time)+' · Players '+last.players+' → '+item.players)
            if(item.identity)last=item
          }
          text(eventTitle,'Process and player changes · '+changes.length)
          if(events.open&&eventList.dataset.signature!==changes.join('|')){
            eventList.dataset.signature=changes.join('|')
            eventList.replaceChildren()
            for(const label of changes.reverse())make(eventList,'li','',label)
          }
          text(note,[online&&current.diskAccessDenied?'Disk tracing denied. Drive rates unavailable.':online&&current?.health,
            online&&current?.quality,'History collected while ECC is open. Gaps indicate unavailable readings.'].filter(Boolean).join(' · '))
          charts.forEach((c,j)=>c.draw(rows,begin,end,sizes[j]))
          if(end-lastPerf>30000){log('PERF','Rendered profile history',performance.now()-start);lastPerf=end}
        }catch{log('ERROR','Profile history could not render. Check the latest server sample.')}
      })
    }
    container.refreshMetrics=refresh
    events.ontoggle=refresh
    const size=new ResizeObserver(refresh)
    size.observe(container)
    container.closest('.window').releaseMetrics=()=>{
      size.disconnect()
      for(const c of charts)c.stop()
    }
    log('CONTEXT','Opened one-hour performance history for '+p.prefix)
    refresh()
  }
  function serverRow(s){
    if(prefix){
      const p=s.servers?.find(p=>p.prefix===prefix)
      return p?.online?{...p,time:s.time,identity:p.generation||p.started||p.pid}:{time:s.time}
    }
    const online=s.servers?.filter(p=>p.online)||[]
    const sum=k=>online.length&&!s.servers.some(p=>p.online==null)&&online.every(p=>valid(p[k]))?online.reduce((total,p)=>total+p[k],0):null
    return {time:s.time,identity:online.map(p=>p.prefix+'-'+(p.generation||p.started)).join('|'),
      cpu:sum('cpu'),ram:sum('ram'),read:sum('read'),write:sum('write'),players:sum('players')}
  }
  // Project each immutable sample once per view. A tab, server or drive
  // change invalidates its projection. A rolling window keeps no old keys alive.
  let viewKey,projected,previousHost,projectedTab
  function visibleRows(source,index,drive){
    const key=JSON.stringify([tab,prefix,drive])
    if(key!==viewKey){
      // A drive comparison alternates between two projections of the same
      // history. Keep just the previous host view and let expired points go.
      const reuse=previousHost?.key===key?previousHost.rows:null
      previousHost=tab==='Host'&&projectedTab==='Host'?{key:viewKey,rows:projected}:null
      projectedTab=tab
      projected=reuse||new WeakMap()
      viewKey=key
    }
    const rows=[]
    for(let i=index;i<source.length;i++){
      const point=source[i]
      if(tab==='Servers'&&!point.servers)continue
      let row=projected.get(point)
      if(!row){
        if(tab==='Servers')row=serverRow(point)
        else if(tab==='AI Metrics')row={...point.ai,time:point.time}
        else{
          const disk=point.disk?.drive===drive?point.disk:point.host?.disks?.find(d=>d.drive===drive)
          row={...point.host,drive,...disk,time:point.time,players:valid(point.players)?point.players:null}
        }
        projected.set(point,row)
      }
      rows.push(row)
    }
    return rows
  }
  function table(labels,rows,empty,onSelect){
    const key=JSON.stringify(rows)
    if(signature===key)return
    signature=key
    details.replaceChildren()
    if(!rows.length){make(details,'p','',empty);return}
    const grid=make(details,'table'),head=make(make(grid,'thead'),'tr')
    for(const label of labels)make(head,'th','',label)
    const body=make(grid,'tbody')
    for(const row of rows){
      const tr=make(body,'tr')
      row.forEach((v,i)=>{
        const cell=make(tr,'td')
        if(i===0&&onSelect)button(cell,v,()=>onSelect(row))
        else cell.textContent=v
      })
    }
  }
  function describe(items){
    const value=items.join('   ·   ')
    text(strip,value)
  }
  function refreshDetails(s){
    if(tab==='AI Metrics'){
      const a=s?.ai
      const source=b=>b==null?'—':b?'Available':'Unavailable'
      describe(['Ollama  '+(a?.configured===false?'Not configured':source(a?.ollama)),'Patch  '+source(a?.patch),'Hermes session  '+source(a?.hermes),
        'Runners  '+fmt(a?.runnerCount),'Runner memory  '+fmt(a?.runnerGiB,' GiB'),a?.phase].filter(Boolean))
      const models=(a?.models||[]).map(m=>[m.name,fmt(m.sizeGiB,' GiB'),fmt(m.vramGiB,' GiB'),fmt(m.context)])
      table(['Loaded model','Size','Model VRAM','Context'],models,window.eccLan?'Model identities stay on the server PC. Only aggregate AI readings are shared.':'No local model readings.')
      text(footer,window.eccLan&&a?'Aggregate readings from the server PC.':a?.note||'Waiting for local AI telemetry.')
    }else if(tab==='Servers'){
      const servers=s?.servers||[]
      const selected=servers.find(p=>p.prefix===prefix)
      const options=servers.map(p=>[p.prefix,p.name+' ['+p.prefix+']'])
      if(prefix&&!selected)options.unshift([prefix,prefix])
      const token=JSON.stringify(options)
      if(choice.dataset.key!==token){
        choice.dataset.key=token
        choice.replaceChildren(new Option('All servers',''))
        for(const [key,label] of options)choice.add(new Option(label,key))
        choice.value=prefix
      }
      const status=p=>p?.online==null?'Unknown':p.online?'Running':'Offline'
      describe(prefix?[status(selected),selected?.name||prefix,selected?.pid?'PID '+selected.pid:null].filter(Boolean):
        [servers.filter(p=>p.online).length+' running',servers.length+' profiles','Combined readings for running servers'])
      const rows=servers.map(p=>[p.name+' ['+p.prefix+']',status(p),fmt(p.cpu,'%'),fmt(p.ram,' GiB'),fmt(p.players)])
      table(['Server','Status','CPU','RAM','Players'],rows,'No profiles are available.',row=>selectServer(servers[rows.indexOf(row)].prefix))
      const active=prefix?selected:servers.find(p=>p.online)
      const denied=prefix?selected?.online&&selected.diskAccessDenied:servers.some(p=>p.online&&p.diskAccessDenied)
      text(footer,window.eccLan?'Account-visible server readings. Missing counters are unavailable over LAN.':
        denied?'Disk tracing denied (ETW). '+(prefix?'Drive rates':'Combined drive rates')+' unavailable. Check tracing permissions on the server PC.':
        active?.online?[active.health||'Waiting for process tree and disk capture',active.quality,
        prefix&&valid(active.owned)?active.owned+' owned processes':null].filter(Boolean).join(' · '):'No active capture for this selection.')
    }else{
      text(playersButton,'Players '+fmt(s?.players))
      const drives=(s?.host?.disks||[]).map(d=>d.drive)
      const token=JSON.stringify(drives)
      if(drivePicker.dataset.key!==token){
        drivePicker.dataset.key=token
        drivePicker.replaceChildren(new Option('Auto',''))
        for(const drive of drives)drivePicker.add(new Option(drive,drive))
      }
      drivePicker.disabled=!drives.length
      drivePicker.value=window.eccPerformanceDrive?.get()??localDrive
    }
  }
  // On software WebView2, uploading six new canvases on one frame caused a
  // hitch every 500 ms. Paint two per frame from the same immutable rows.
  // A change of visibility, tab or range supersedes remaining work.
  let pendingPaint=0
  function stopBatch(){
    if(pendingPaint)cancelAnimationFrame(pendingPaint)
    pendingPaint=0
  }
  const historical=()=>tab==='History'||tab==='Resource planning'
  function updateReadout(s,now){
    const current=s&&now-s.time<gap
    live.dataset.current=String(!paused&&!!current)
    text(live,paused?'Paused · '+time.format(now):s?(current?'Live · ':'Last sample · ')+time.format(s.time):'Waiting for metrics')
    refreshDetails(current?s:null)
  }
  // A direct launch into Performance can beat the browser's first paint.
  // Present the shell and readings first. Creating the first drawing surface
  // earlier can block the UI waiting for Chromium's graphics process.
  let surfaceReady=false,firstPaintObserver
  function canPaint(){
    if(surfaceReady)return true
    if(firstPaintObserver)return false
    const started=performance.now()
    if(started>=1000||!window.PerformanceObserver?.supportedEntryTypes?.includes('paint')||performance.getEntriesByType('paint').length){
      surfaceReady=true
      return true
    }
    function ready(){
      if(surfaceReady)return
      surfaceReady=true
      clearTimeout(fallback)
      firstPaintObserver.disconnect()
      firstPaintObserver=null
      log('PERF','Wait for the browser to present the shell before drawing charts',performance.now()-started)
      queue()
    }
    firstPaintObserver=new PerformanceObserver(ready)
    // Some embedded pages never publish paint timing. Limit the wait to
    // the first second of the document, never a second after navigation.
    const fallback=setTimeout(ready,1000-started)
    firstPaintObserver.observe({type:'paint',buffered:true})
    return false
  }
  function render(){
    frame=0
    if(historical()||!activeBoard||!root?.isConnected||root.hidden||document.hidden)return
    if(detail ? !detail.curve.size[0] : !curves.some(c=>c.size[0]))return
    const before=performance.now()
    try{
      const source=paused?.samples||history,now=paused?.time??Date.now()
      const s=source.at(-1),current=s&&now-s.time<gap
      const end=now,begin=end-(detail?retention:range*60000)
      let i=source.length
      while(i>0&&source[i-1].time>begin)i--
      const drive=(window.eccPerformanceDrive?.get()??localDrive)||window.eccPerformanceDrive?.automatic?.()||s?.disk?.drive
      const rows=visibleRows(source,i,drive)
      let expires=current?gap-(now-s.time):0
      if(!current)rows.push({time:end})
      else if(tab==='Host'){
        const elapsed=now-s.time,livePoint=elapsedHardware(s,elapsed)
        if(livePoint!==s)rows[rows.length-1]=visibleRows([livePoint],0,drive)[0]
        const h=livePoint.host
        if(h.hardwareStatus==='Fresh'){
          for(const age of [h.hardwareAgeMs,valid(h.cpuTemp)?h.cpuTempAgeMs:null]){
            if(valid(age))expires=Math.min(expires,hardwareLimit-age-elapsed+1)
          }
        }
      }
      clearTimeout(timer)
      if(!paused&&current)timer=setTimeout(queue,Math.max(1,expires+50))
      if(!canPaint()){
        if(detail)detail.curve.draw(rows,begin,end,[0,0])
        else{
          updateReadout(s,end)
          for(const c of curves)c.draw(rows,begin,end,[0,0])
        }
        log('PERF','Prepared performance readings before the first browser paint',performance.now()-before)
        return
      }
      if(detail){
        detail.curve.draw(rows,begin,end,detail.curve.size)
        detail.summaries.forEach(update=>update(rows))
        log('PERF','Rendered 30-minute graph and statistics',performance.now()-before)
        return
      }
      updateReadout(s,end)
      clearTimeout(resizeTimer)
      resizePending=false
      const batch=curves
      // Show the selected drive in the first pair, then resume normal sampling order.
      const order=tab==='Host'?(driveChangePending?[4,0,3,1,2]:[0,3,1,4,2]):null
      driveChangePending=false
      let index=0,cost=performance.now()-before
      function paint(){
        pendingPaint=0
        if(batch!==curves||!activeBoard||root.hidden||document.hidden||detail)return
        const start=performance.now()
        try{
          const until=Math.min(index+2,batch.length)
          for(;index<until;index++){
            const c=batch[order?order[index]:index]
            c.draw(rows,begin,end,c.size)
          }
          cost+=performance.now()-start
          if(index<batch.length){pendingPaint=requestAnimationFrame(paint);return}
          const newer=!paused&&s!==latest()
          hostPaint=tab==='Host'&&!newer?{range,dpr:devicePixelRatio}:null
          log('PERF','Rendered performance charts · '+tab+' · '+batch.length+' visible',cost)
          if(newer)queue()
        }catch{
          text(live,'Unable to draw metrics')
          log('ERROR','Could not draw the current performance chart. Reopen Performance to rebuild its drawing surface. Sampling continues.')
        }
      }
      paint()
    }catch{
      text(live,'Unable to draw metrics')
      log('ERROR','Could not prepare the selected performance history. Check the latest reading and reopen Performance to retry.')
    }
  }
  function queue(){
    stopBatch()
    if(!historical()&&activeBoard&&root&&!frame&&!root.hidden&&!document.hidden)frame=requestAnimationFrame(render)
  }
  function selectServer(key){
    closeDetail()
    prefix=key
    choice.value=key
    log('CONTEXT','Selected server readings')
    queue()
  }
  function build(preparing=false){
    driveChangePending=false
    stopBatch()
    closeDetail()
    for(const c of curves)c.stop()
    clearTimeout(resizeTimer)
    hostPaint=null
    resizePending=false
    signature=null
    root.dataset.view=tab
    root.replaceChildren()
    const bar=make(root,'div','pf-bar'),title=make(bar,'h2','','Performance')
    title.insertAdjacentHTML('afterbegin',ico('Performance'))
    const nav=hostOnly()?null:make(bar,'div','pf-switch')
    if(nav){
      nav.setAttribute('role','group')
      nav.setAttribute('aria-label','Performance views')
    }
    const views=window.eccLan?(window.eccLan.state?.metrics?['Host','Servers']:['Servers']):['Host','Servers','AI Metrics']
    if(window.eccLan?.performanceRead)views.push('AI Metrics')
    if((window.eccLan?window.eccLan.performanceRead:window.planningRequest)&&window.eccPlanning&&window.eccHistoryView)views.push('History','Resource planning')
    for(const name of hostOnly()?[]:views){
      const b=button(nav,name,()=>{
        if(name===tab)return
        tab=name
        log('CONTEXT','Opened '+name+' tab')
        build()
        root.querySelector('.pf-switch button[aria-pressed=true]')?.focus({preventScroll:true})
      })
      b.setAttribute('aria-pressed',String(tab===name))
    }
    if(historical()){
      suspend()
      observer?.disconnect()
      curves=[]
      live=paused=null
      const body=make(root,'div','p12')
      if(tab==='History')window.eccHistoryView(body,profiles)
      else window.eccPlanning.mount(body,profiles)
      return
    }
    if(tab==='Host'){
      button(bar,'Temperature',()=>openDetail(['Temperatures','cpu',gold,'cpuTemp',' °C',null,r=>[r.cpuTempSource||'CPU',r.cpuTempStatus].filter(Boolean).join(' · '),['gpuTemp',blue,'CPU','GPU']]))
      if(!hostOnly()&&!window.eccLan)button(bar,'Sensors',sensors)
      playersButton=button(bar,'Players —',()=>openDetail(['Players','people',mint,'players','',null,()=>'Confirmed total across the fleet']))
      const disk=make(bar,'label','pf-drive','Disk ')
      drivePicker=make(disk,'select')
      drivePicker.setAttribute('aria-label','Performance disk')
      drivePicker.onchange=()=>{
        localDrive=drivePicker.value
        driveChangePending=true
        window.eccPerformanceDrive?.set(localDrive)
        log('CONTEXT','Changed performance drive selection')
        queue()
      }
    }
    if(tab==='Servers'){
      choice=make(bar,'select')
      choice.setAttribute('aria-label','Select server')
      choice.onchange=()=>selectServer(choice.value)
    }
    const defs=tab==='Host'?host:tab==='Servers'?server:ai
    const label=make(bar,'label','pf-primary','Primary ')
    const resource=make(label,'select')
    for(const [name] of defs)resource.add(new Option(name,name))
    resource.value=primary.get(tab)||defs[0][0]
    make(bar,'i')
    live=make(bar,'span','pf-live')
    const pause=button(bar,paused?'Resume':'Pause',()=>{
      paused=paused?null:{samples:history.slice(),time:Date.now()}
      text(pause,paused?'Resume':'Pause')
      log('CONTEXT',paused?'Paused graph display while collecting samples':'Resumed live graph display')
      queue()
    })
    const ranges=make(bar,'div','pf-switch pf-range')
    for(const n of [1,10,30]){
      const b=button(ranges,n+'m',()=>{
        range=n
        for(const x of ranges.children)x.setAttribute('aria-pressed',String(x===b))
        log('DEBUG','Changed performance time range')
        queue()
      })
      b.setAttribute('aria-pressed',String(range===n))
    }
    const preview=button(bar,'Preview curve',()=>{
      proposedCurve=!proposedCurve
      preview.setAttribute('aria-pressed',String(proposedCurve))
      log('DEBUG',proposedCurve?'Previewing proposed time compression':'Restored default time compression')
      queue()
    })
    preview.setAttribute('aria-pressed',String(proposedCurve))
    preview.dataset.tip='30m preview · 35% latest minute · 25% minutes 1–3 · 25% minutes 3–10 · 15% older'
    const content=make(root,'div','pf-content')
    if(tab!=='Host')strip=make(content,'div','pf-strip')
    const grid=make(content,'div','pf-curves')
    curves=defs.map(def=>chart(grid,def))
    function promote(){
      primary.set(tab,resource.value)
      curves.forEach((curve,i)=>curve.box.parentElement.classList.toggle('pf-main',defs[i][0]===resource.value))
      log('DEBUG','Primary performance graph '+resource.value)
    }
    resource.onchange=promote
    promote()
    if(tab!=='Host')details=make(content,'div','pf-details')
    footer=tab==='Host'?null:make(content,'div','pf-note')
    observer?.disconnect()
    // Consume the browser's completed layout instead of forcing a synchronous
    // measurement during navigation or while resizing a panel.
    observer=new ResizeObserver(entries=>{
      let changed=false,initial=false
      for(const entry of entries){
        const c=detail?.curve.box===entry.target?detail.curve:curves.find(item=>item.box===entry.target)
        const w=Math.round(entry.contentRect.width),h=Math.round(entry.contentRect.height)
        if(!c||!w||!h||(c.size[0]===w&&c.size[1]===h))continue
        if(!c.size[0]||!c.size[1])initial=true
        c.size=[w,h]
        changed=true
      }
      if(!changed)return
      // CSS scales the current canvas while the border moves. Reallocate
      // backing stores when motion settles or fresh telemetry arrives. Keep
      // the cached paint valid across tab switches during the same drag.
      clearTimeout(resizeTimer)
      if(initial)queue()
      else {
        resizePending=true
        settleCharts()
      }
    })
    // The hidden measurement area has different bounds from the active
    // board. Only observe real chart sizes so the first paint does not
    // allocate a second set of canvases after the resize delay.
    if(!preparing)observeCharts()
    // The first observer delivery queues a paint with measured dimensions.
  }
  function observeCharts(){
    // The status and drive selector can wrap the toolbar onto another line.
    // Fill both before measuring the space left for the five host graphs.
    if(tab==='Host')updateReadout((paused?.samples||history).at(-1),paused?.time??Date.now())
    curves.forEach(c=>observer.observe(c.box))
  }
  function suspend(){
    stopBatch()
    clearTimeout(timer)
    clearTimeout(resizeTimer)
    if(frame)cancelAnimationFrame(frame)
    frame=0
    hostPaint=null
    for(const c of curves)c.stop()
    detail?.curve.stop()
  }
  function leave(){
    if(!activeBoard)return
    activeBoard=false
    closeDetail()
    suspend()
    if(document.body.classList.contains('pf-active')){
      document.body.classList.remove('pf-active')
      document.body.classList.add('pf-restored')
      // Only repaint after the shell has finished switching sections.
      requestAnimationFrame(()=>{if(!document.body.classList.contains('pf-active'))window.eccGraphs.restartPlots()})
    }
  }
  function refreshAppearance(){
    colors.clear()
    hostPaint=null
    queue()
    document.querySelector('.serverMetrics')?.refreshMetrics?.()
  }
  window.addEventListener('ecc-theme-change',refreshAppearance)
  window.eccGraphs.reduced.addEventListener?.('change',refreshAppearance)
  document.addEventListener('visibilitychange',()=>document.hidden?suspend():refreshAppearance())
  function sharedDisk(d){
    if(!d)return null
    const {drive,busType,mediaType,free,total,busy,read,write}=d
    return {drive,busType,mediaType,free,total,busy,read,write}
  }
  // Keep the browser feed independent of server identities, AI state,
  // temperature driver diagnostics and other desktop-only fields.
  function sharedSample({time,players,host,disk,ai}){
    const {cpu,cpuTemp,cpuName,ram,ramTotal,ramSpeedMts,ramType,ramSpeedSource,ramTimings,gpu,gpuTemp,gpuName,gpuClockMhz,
      vram,vramTotal,vramClockMhz,networkIn,networkOut,disks}=host||{}
    const age=key=>host?.[key]===undefined?undefined:nonnegative(host[key])
    const summary=ai?{configured:ai.configured,ollama:ai.ollama,patch:ai.patch,hermes:ai.hermes,
      runnerCount:ai.runnerCount,runnerGiB:ai.runnerGiB,requestMs:ai.requestMs,firstTextMs:ai.firstTextMs,
      promptTokens:ai.promptTokens,outputTokens:ai.outputTokens,cacheReadTokens:ai.cacheReadTokens,
      cacheWriteTokens:ai.cacheWriteTokens,apiCalls:ai.apiCalls}:undefined
    return {time,ai:summary,players:valid(players)?players:null,disk:sharedDisk(disk),host:{
      hardwareStatus:hardwareState(host||{}),hardwareAgeMs:age('hardwareAgeMs'),cpuTempAgeMs:age('cpuTempAgeMs'),
      cpu,cpuTemp,cpuName,ram,ramTotal,ramSpeedMts,ramType,ramSpeedSource,ramTimings,gpu,gpuTemp,gpuName,gpuClockMhz,
      vram,vramTotal,vramClockMhz,networkIn,networkOut,disks:(disks||[]).map(sharedDisk)}}
  }
  return {
    normalizeSample,
    sensors,
    openProfile,
    leave,
    resetBrowser(){
      leave()
      observer?.disconnect()
      root?.replaceChildren()
      history.length=0
      lastInput=undefined
      sessions.clear()
      primary.clear()
      localDrive=''
      root=observer=projected=viewKey=previousHost=projectedTab=paused=live=drivePicker=playersButton=details=strip=choice=footer=null
      range=10
      proposedCurve=false
      curves=[]
    },
    hostSummary(){
      const point=latest(),age=point&&Date.now()-point.time
      const current=point&&age<gap?elapsedHardware(point,age):null
      const h=current?.host
      return {cpu:h?.cpu??null,gpu:h?.gpu??null,ram:h?.ramTotal>0&&valid(h.ram)?100*h.ram/h.ramTotal:null,
        bot:h?point.bot:null,localAi:h?point.localAi:null,
        samples:h?history.slice(-10).map(s=>sharedSample(s===point?current:s)):[]}
    },
    closeDetail,
    // Prepare just the host controls. The first visible render still takes
    // the current sample and drive, including changes during startup.
    prepareHost(container){
      if(root||activeBoard||!container.hidden||window.eccLan&&!window.eccLan.state?.metrics)return false
      root=container
      prefix=''
      tab='Host'
      try{
        build(true)
        // Measure empty labels without projecting history or painting canvases.
        const now=Date.now()
        for(const curve of curves)curve.draw([{time:now}],now-range*60000,now,[0,0])
        return true
      }catch(error){
        observer?.disconnect()
        root=live=null
        container.replaceChildren()
        throw error
      }
    },
    mount(container,initialPrefix){
      activeBoard=true
      if(container.dataset.hostOnly==='true')initialPrefix=''
      else if(!document.body.classList.contains('pf-active')){
        document.body.classList.remove('pf-restored')
        document.body.classList.add('pf-active')
        window.eccGraphs.restartPlots()
      }
      const serversOnly=window.eccLan&&!window.eccLan.state?.metrics
      if(!serversOnly&&root===container&&!initialPrefix&&tab==='Host'&&live?.isConnected){
        log('CONTEXT','Opened Host metrics')
        if(curves.length&&!curves[0].size[0]){
          observeCharts()
          return
        }
        // Hidden samples invalidate the cache even for same-time corrections.
        // A stale trace must advance to the current time when reopened.
        if(hostPaint?.range===range&&hostPaint.dpr===devicePixelRatio&&
          (!latest()||Date.now()-latest().time<gap)){
          if(resizePending)settleCharts()
          return
        }
        queue()
        return
      }
      root=container
      prefix=initialPrefix||''
      tab=prefix||serversOnly?'Servers':'Host'
      log('CONTEXT','Opened '+tab+' metrics')
      build()
    },
    sample(point){
      if(!valid(point?.time)){log('ERROR','Missing performance sample time. Skipped this reading and kept the previous history. Check the sampler if the graph stops updating.');return}
      // Compare payloads only for equal timestamps. A corrected record still
      // replaces its predecessor, including corrections to per-server fields.
      if(point.time===lastInput?.time&&(point===lastInput||JSON.stringify(point)===JSON.stringify(lastInput)))return
      lastInput=point
      point=normalizeSample(point)
      const active=point.servers?.find(p=>p.online&&p.health)
      const health=active?.health||''
      const phase=health.split(' / ')[0]
      // Keep a stable, redacted cause. Changing interval counters must not trigger new alerts.
      const cause=!/unavailable/i.test(phase)?'':
        /reported trace loss/i.test(health)?'Trace events lost':
        /attribution|unresolved owned/i.test(health)?'Process attribution incomplete':
        /correlation/i.test(health)?'Trace correlation failed':
        /baseline/i.test(health)?'Process baseline changed':''
      const capture=cause?phase+' / '+cause:phase
      if(capture!==lastCapture){
        log(/unavailable|cleanuppending/i.test(capture)?'ERROR':'CONTEXT',capture||'No current process tree sample')
        lastCapture=capture
      }
      if(valid(active?.sampleMs)&&point.time-lastTiming>=30000){
        log('PERF','Process tree and disk sample',active.sampleMs)
        lastTiming=point.time
      }
      hostPaint=null
      if(point.time<latest()?.time)history.length=0
      if(point.time===latest()?.time)history.pop()
      history.push(point)
      collectProfiles(point)
      while(history.length>3601||history[0].time<point.time-retention)history.shift()
      // Finish the current snapshot even if a burst of samples arrives.
      // The final slice schedules one refresh using the most recent sample.
      if(!paused&&!pendingPaint)queue()
    }
  }
})()


// Shared motion for the desktop and LAN shells. Keep this in the existing
// signed asset inventory so already installed portable clients can update.
;(()=>{
  // Opt-in for this session. Never animate the shell, focused controls or logs.
  const media=matchMedia('(prefers-reduced-motion: reduce)')
  const nav=document.querySelector('main>nav')
  const log=(level,message,ms)=>window.eccDiagnostic?.(level,'Navigation',message,ms)
  let enabled=false,previous,fade,slide,marker
  function cancel(){
    fade?.cancel()
    slide?.cancel()
    marker?.remove()
    fade=slide=marker=undefined
  }
  function select(button,page){
    if(!button||!page||button===previous)return
    const from=previous
    previous=button
    cancel()
    if(!enabled||!from?.isConnected||document.hidden||media.matches||
       document.documentElement.classList.contains('reduce-motion'))return
    const start=performance.now()
    try{log('DEBUG','Checking the optional page transition.')
      const a=from.getBoundingClientRect(),b=button.getBoundingClientRect()
      if(!a.width||!b.width)return
      const timing={duration:210,easing:'cubic-bezier(.2,.75,.25,1)'}
      // Only animate when both navigation targets have a measured width.
      fade=page.animate([{opacity:.38,transform:'translateX('+(a.top>b.top?-14:14)+'px)'},{opacity:1,transform:'none'}],timing)
      // A separate marker leaves status dots and the button hit area untouched.
      marker=document.createElement('span')
      marker.setAttribute('aria-hidden','true')
      Object.assign(marker.style,{position:'fixed',pointerEvents:'none',zIndex:'20',width:'3px',height:b.height+'px',
        top:b.top+'px',left:b.left+'px',borderRadius:'2px',background:'var(--cyan,#23eeff)'})
      document.body.append(marker)
      slide=marker.animate([{transform:'translate('+(a.left-b.left)+'px,'+(a.top-b.top)+'px)'},{transform:'none'}],timing)
      log('CONTEXT','The selected page opened. Live Logs remain in place.')
      slide.onfinish=e=>{
        if(e.target!==slide)return
        cancel()
        log('PERF','Section transition including presentation',performance.now()-start)
      }
    }catch{
      cancel()
      log('CONTEXT','ECC canceled the animation. The selected page remains open.');log('ERROR','Navigation animation unavailable. Verify the selected page and disable the navigation preview if this repeats.');log('PERF','Time before the optional transition failed',performance.now()-start)
    }
  }
  function reset(){
    enabled=false
    previous=undefined
    cancel()
  }
  window.eccNavigation={
    get enabled(){return enabled},
    toggle(){
      enabled=!enabled
      cancel()
      log('CONTEXT',enabled?'Navigation preview enabled for this session. Reduced motion still applies.':'Navigation preview disabled.')
      return enabled
    },select,reset
  }
  for(const event of ['ecc-motion-change','resize','pagehide'])window.addEventListener(event,cancel)
  document.addEventListener('visibilitychange',cancel)
  media.addEventListener('change',cancel)
  if(nav){
    const update=()=>select(nav.querySelector('button[aria-current]'),nav.parentElement.querySelector(':scope > section:not([hidden]):not(#metrics)'))
    new MutationObserver(update).observe(nav,{subtree:true,attributes:true,attributeFilter:['aria-current']})
    document.addEventListener('DOMContentLoaded',update,{once:true})
  }
})()
;globalThis.eccScriptTrace?.('finish','performance.js');
