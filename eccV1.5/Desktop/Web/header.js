'use strict'
;globalThis.eccScriptTrace?.('start','header.js');

function headerStatusFresh(p,error,now){
  const age=now-p.observedAt
  return !error&&p.checked&&!p.unknown&&age>=0&&age<6000
}

function confirmedPlayerCount(p,now){
  return p.online&&Number.isSafeInteger(p.players)&&p.players>=0&&
    Number.isFinite(p.playersObserved)&&Number.isFinite(p.playersUntil)&&
    (!p.started||p.playersObserved>=(p.rosterStart??p.started))&&p.playersObserved<=now&&now<p.playersUntil&&now-p.playersObserved<30000?p.players:null
}

function headerPlayerSummary(rows,error,now){
  let total=0,complete=!error
  const details=[]
  for(const p of rows){
    if(!headerStatusFresh(p,error,now)){
      complete=false
      details.push(p.profile+' · status unavailable or stale')
      continue
    }
    if(!p.online)continue
    const count=confirmedPlayerCount(p,now)
    if(count!==null)total+=count
    else complete=false
    details.push(p.profile+' · '+(count!==null?count+' confirmed '+Math.floor((now-p.playersObserved)/1000)+' s ago':'no confirmed count')+' · status '+Math.floor((now-p.observedAt)/1000)+' s ago')
  }
  return {total:complete?total:'—',title:[complete?'Confirmed total · '+total:'Incomplete · total unavailable',...details].join('\n')}
}

// Keep the card mounted across telemetry updates. Never change a native title while hovering.
function metricDetails(strip){
  const cards=[...strip.children],details=[]
  const tip=document.createElement('aside')
  tip.className='metric-detail'
  tip.id='metric-detail'
  tip.setAttribute('role','tooltip')
  const heading=document.createElement('strong'),body=document.createElement('div')
  tip.append(heading,body)
  document.body.append(tip)
  let active=-1,anchor,placementError=false
  const log=(level,msg,ms)=>window.eccDiagnostic?.(level,'Performance',msg,ms)
  const place=()=>{
    if(active<0)return
    const r=cards[active].getBoundingClientRect()
    if(!r.width||!r.height){
      if(!placementError)log('ERROR','Metric card has no visible anchor. Closed the detail panel.')
      placementError=true
      close()
      return
    }
    placementError=false
    tip.style.left=Math.max(8,Math.min(innerWidth-tip.offsetWidth-8,r.left+r.width/2-tip.offsetWidth/2))+'px'
    tip.style.top=Math.max(8,Math.min(innerHeight-tip.offsetHeight-8,r.bottom+8))+'px'
  }
  const close=()=>{
    anchor?.removeAttribute('aria-describedby')
    active=-1
    tip.classList.remove('visible')
    tip.setAttribute('aria-hidden','true')
  }
  const update=(i,value)=>{
    details[i]=value
    if(active===i&&body.textContent!==value)body.textContent=value
  }
  cards.forEach((card,i)=>{
    const target=card.querySelector('button')||card
    if(target===card)card.tabIndex=0
    const show=()=>{
      if(target.getAttribute('aria-expanded')==='true'||document.querySelector('dialog[open]'))return
      const start=performance.now()
      close()
      active=i
      anchor=target
      heading.textContent=card.querySelector('b').textContent.replace('⌄','').trim()
      update(i,details[i]||[...target.querySelectorAll('span')].map(s=>s.textContent).join(' · '))
      tip.removeAttribute('aria-hidden')
      target.setAttribute('aria-describedby',tip.id)
      place()
      if(active!==i)return
      tip.classList.add('visible')
      log('DEBUG','Opened metric details for '+heading.textContent)
      log('PERF','Displayed metric details from cached readings.',performance.now()-start)
    }
    card.addEventListener('pointerenter',e=>{if(e.pointerType!=='touch')show()})
    card.addEventListener('pointerleave',()=>{if(active===i)close()})
    target.addEventListener('focus',()=>{if(target.matches(':focus-visible'))show()})
    target.addEventListener('blur',()=>{if(active===i)close()})
    target.addEventListener('click',close)
  })
  close()
  window.addEventListener('blur',close)
  window.addEventListener('resize',place)
  window.addEventListener('keydown',e=>{if(e.key==='Escape')close()})
  new ResizeObserver(place).observe(tip)
  log('CONTEXT','Metric cards use the displayed measurements without extra sensor requests.')
  return update
}

function connectPerformanceHeader(strip,detail,lan=null){
  return attachMetricSource(strip,detail,lan,lan?.series??series,lan?.outbound??outboundSeries,lan?.paint??paintPlots)
}
function attachMetricSource(strip,detail,lan,series,outboundSeries,paintPlots){
  if(!lan)strip.children[0].ondblclick=()=>window.eccPerformance.sensors()
  const picker=strip.querySelector('#disk-picker'),menu=strip.querySelector('#disk-menu')
  const labels=[...strip.children].map(el=>el.querySelectorAll('span'))
  const fmt=(n,suffix='',digits=0)=>Number.isFinite(n)?n.toFixed(digits)+suffix:'—'
  const pair=(i,a,b)=>{
    if(labels[i][0].textContent!==a)labels[i][0].textContent=a
    if(labels[i][1].textContent!==b)labels[i][1].textContent=b
  }
  const driveHistory=new Map()
  let selected='',latest,automatic,previousGpu,staleTimer,sensorTimer,previousInput,menuKey=''
  function toggle(open){
    menu.hidden=!open
    picker.setAttribute('aria-expanded',String(open))
  }
  picker.onclick=()=>toggle(menu.hidden)
  document.addEventListener('pointerdown',e=>{if(!picker.parentElement.contains(e.target))toggle(false)})
  document.addEventListener('keydown',e=>{
    if(e.key==='Escape'&&!menu.hidden){e.stopImmediatePropagation();toggle(false);picker.focus()}
  },true)
  function disks({host,eccDrive}){
    const drives=host.disks||[]
    const counts=new Map()
    for(const p of (lan?[]:profiles)){
      const drive=p.setup?.directory?.slice(0,2).toUpperCase()
      if(drive)counts.set(drive,1+(counts.get(drive)||0))
    }
    const ecc=drives.find(d=>d.drive===eccDrive)
    const top=drives.reduce((best,d)=>(counts.get(d.drive)||0)>(counts.get(best?.drive)||0)?d:best,null)
    const manual=drives.find(d=>d.drive===selected)
    if(!manual)selected=''
    automatic=top||ecc||drives[0]
    const current=manual||automatic
    detail(4,current?'Host '+current.drive+' · '+fmt(current.free,'',1)+' / '+fmt(current.total,' GiB',1)+' free · '+fmt(current.busy,'% busy')+
      '\nRead '+fmt(current.read,' MiB/s',2)+' · Write '+fmt(current.write,' MiB/s',2):'Host disk unavailable')
    // The compact strip and board follow the same selection. Keep each
    // drive's own timestamps so switching back never splices or loses data.
    series[4]=driveHistory.get(current?.drive)||[]
    const summary=d=>d?d.drive+' '+fmt(d.free,' GiB'):'—'
    pair(4,summary(manual||ecc||current),!manual&&ecc&&top&&ecc!==top?summary(top)+' servers':fmt(current?.busy,'% busy'))
    const key=JSON.stringify([selected,...drives.map(d=>[d.drive,counts.get(d.drive)])])
    if(menuKey!==key){
      menuKey=key
      menu.replaceChildren()
      for(const d of [null,...drives]){
        const btn=document.createElement('button')
        const id=d?.drive||''
        btn.textContent=lan?id||'Automatic':d?id+(d===ecc?' · ECC':'')+' · '+(counts.get(id)||0)+' profiles':'Automatic · ECC and most profiles'
        btn.setAttribute('aria-pressed',String(id===selected))
        btn.onclick=()=>{selected=id;toggle(false);disks(latest);paintPlots();picker.focus()}
        menu.append(btn)
      }
    }
    return current??null
  }
  window.eccPerformanceDrive={get:()=>selected,automatic:()=>automatic?.drive,set:id=>{
    if(!latest||id&&!latest.host.disks?.some(d=>d.drive===id))return
    selected=id
    toggle(false)
    disks(latest)
  }}
  function resetStrip(){
    clearTimeout(staleTimer)
    clearTimeout(sensorTimer)
    latest=automatic=previousGpu=previousInput=undefined
    selected=menuKey=''
    toggle(false)
    picker.disabled=true
    menu.replaceChildren()
    driveHistory.clear()
    for(const list of series.slice(0,6))list.length=0
    outboundSeries.length=0
    for(let i=0;i<7;i++){pair(i,'—','Unavailable');detail(i,'No recent sample')}
    delete strip.dataset.sample
    paintPlots()
  }
  function receive(data){
    if(data?.type!=='performance.sample')return
    const elapsed=Date.now()-data.time
    if(!Number.isFinite(data.time)||elapsed<0||elapsed>=6000||!data.host||data.time<latest?.time)return
    if(data.time===latest?.time&&JSON.stringify(data)===JSON.stringify(previousInput))return
    previousInput=data
    data=window.eccPerformance?.normalizeSample?.(data,elapsed)??data
    picker.disabled=false
    latest=data
    const h=data.host,ai=data.ai
    const present=new Set()
    for(const d of h.disks||[]){
      if(!d.drive)continue
      present.add(d.drive)
      if(!driveHistory.has(d.drive))driveHistory.set(d.drive,[])
      window.eccGraphs.push(driveHistory.get(d.drive),d.busy,data.time)
    }
    for(const key of driveHistory.keys())if(!present.has(key))driveHistory.delete(key)
    const disk=disks(data)
    const used=h.ramTotal>0&&Number.isFinite(h.ram)?100*h.ram/h.ramTotal:null
    function sensorLabels(h,delay){
      const age=[h.hardwareStatus,Number.isFinite(h.hardwareAgeMs)?fmt((h.hardwareAgeMs+delay)/1000,' s old',1):'No sensor sample'].filter(Boolean).join(' · ')
      const cpuAge=Number.isFinite(h.cpuTempAgeMs)?fmt((h.cpuTempAgeMs+delay)/1000,' s old',1):age
      const gpuKey=JSON.stringify([h.gpuName,h.gpuSource])
      if(previousGpu!==gpuKey){series[2].length=0;previousGpu=gpuKey}
      pair(0,fmt(h.cpu,'%'),fmt(h.cpuTemp,' °C'))
      detail(0,'Host CPU including ECC · '+fmt(h.cpu,'%',1)+' · '+(h.cpuSource||'Unavailable')+'\n'+
        (h.cpuTempStatus==='NeedsDriver'?'CPU temperature requires the PawnIO driver':fmt(h.cpuTemp,' °C',1)+' · '+(h.cpuTempSource||'Unavailable')+' · '+(h.cpuTempStatus||'Unavailable'))+' · '+cpuAge)
      pair(1,fmt(h.ram)+' / '+fmt(h.ramTotal,' GiB'),fmt(used,'% used'))
      const rateLabel=h.ramSpeedSource==='Mixed'?'Mixed speeds':h.ramSpeedMts>0?
        [h.ramSpeedSource,h.ramSpeedMts,'MT/s'].filter(Boolean).join(' '):'Data rate unavailable'
      detail(1,'Host physical memory · '+(h.ramType||'Type unavailable')+' · '+rateLabel+
        '\nCL–tRCD–tRP–tRAS · '+(h.ramTimings||'Not reported by host')+
        '\nUsed '+fmt(h.ram,' GiB',2)+' ('+fmt(used,'%',1)+') · Available '+fmt(h.ramAvailable,' GiB',2)+' · Usable '+fmt(h.ramTotal,' GiB',2))
      pair(2,fmt(h.gpu,'%')+' · '+fmt(h.gpuTemp,' °C'),'VRAM '+fmt(h.vram,'',1)+' / '+fmt(h.vramTotal,' GiB'))
      detail(2,(h.gpuName||'Unknown adapter')+' · '+(h.gpuSource||'Unavailable')+' · '+age+'\nHost GPU '+fmt(h.gpu,'%',1)+' · '+fmt(h.gpuTemp,' °C',1)+' · Dedicated VRAM '+fmt(h.vram,'',2)+' / '+fmt(h.vramTotal,' GiB',2))
      clearTimeout(sensorTimer)
      const due=Math.min(...[h.hardwareAgeMs,h.cpuTempAgeMs].filter(a=>Number.isFinite(a)&&a>=0&&a+delay<=20000).map(a=>20001-a-delay))
      if(due<6000-delay&&window.eccPerformance?.normalizeSample)sensorTimer=setTimeout(()=>{
        const age=Date.now()-data.time
        if(age>=0&&age<6000)sensorLabels(window.eccPerformance.normalizeSample(data,age).host,age)
      },due)
    }
    sensorLabels(h,elapsed)
    const rate=n=>n>=1024?fmt(n/1024,' GiB/s',1):fmt(n,' MiB/s',n>=100?0:1)
    pair(3,'↓ '+rate(h.networkIn),'↑ '+rate(h.networkOut))
    detail(3,'↓ In · Received '+fmt(h.networkIn,' MiB/s',2)+'\n↑ Out · Sent '+fmt(h.networkOut,' MiB/s',2)+'\nExcludes loopback and tunnels')
    const now=Date.now(),players=lan?{total:data.players??'—',title:'Confirmed host player total'}:headerPlayerSummary(profiles,serverStatusError,now)
    pair(5,String(players.total),players.total==='—'?'Incomplete':'Confirmed')
    detail(5,players.title)
    if(lan)pair(6,data.bot?'Bot '+data.bot:'—',data.localAi?'AI '+data.localAi:'AI —')
    else pair(6,discordState?.connected?(discordState.status==='Connected'?'Bot online':'Bot retrying'):'Bot offline',ai?.ollama?ai.models.length+' loaded models':ai?.hermes?'Hermes session':'AI —')
    detail(6,labels[6][0].textContent+' · '+labels[6][1].textContent)
    const values=[h.cpu,used,h.gpu,h.networkIn]
    window.eccGraphs.push(outboundSeries,h.networkOut,data.time)
    values.forEach((v,i)=>window.eccGraphs.push(series[i],Number.isFinite(v)?v:null,data.time))
    window.eccGraphs.push(series[5],players.total,data.time)
    paintPlots()
    clearTimeout(staleTimer)
    staleTimer=setTimeout(()=>{
      for(const i of [0,1,2,3,4,6]){
        pair(i,'—','No sample')
        detail(i,'No recent sample')
      }
      latest=automatic=previousInput=undefined
      clearTimeout(sensorTimer)
      delete strip.dataset.sample
      detail(4,'No recent sample')
      toggle(false)
      picker.disabled=true
      const currentPlayers=lan?{total:'—',title:'No recent sample'}:headerPlayerSummary(profiles,serverStatusError,Date.now())
      pair(5,String(currentPlayers.total),currentPlayers.total==='—'?'Incomplete':'Confirmed')
      detail(5,currentPlayers.title)
      for(const arr of series.slice(0,6))arr.length=0
      driveHistory.clear()
      outboundSeries.length=0
      paintPlots()
      window.eccDiagnostic('WARN','Performance','No host telemetry received for six seconds')
    },6000-elapsed)
    if(lan){strip.dataset.sample=String(data.time);return}
    window.eccPerformance.sample({...data,disk,players:Number.isFinite(players.total)?players.total:null,
      bot:discordState?.connected?(discordState.status==='Connected'?'online':'retrying'):'offline',
      localAi:ai?.ollama?'local':ai?.hermes?'hermes':null,servers:profiles.map(p=>{
      const known=headerStatusFresh(p,serverStatusError,now)
      const age=now-p.tree?.time
      const tree=known&&p.online&&age>=0&&age<6000?p.tree:null
      return {prefix:p.prefix,name:p.profile,online:known?p.online:null,pid:known?p.pid:null,started:p.started,
        ...tree,cpu:tree?.cpu??null,ram:tree?.ram??null,players:known?confirmedPlayerCount(p,now):null}
    })})
    strip.dataset.sample=String(data.time)
  }
  if(lan)return {receive,reset:resetStrip}
  window.chrome.webview.addEventListener('message',({data})=>receive(data))
}

function attachShellCaption(bar,mode,host){
  if(!host)return
  const actions=document.createElement('div')
  actions.className='shell-actions'
  actions.setAttribute('role','group')
  actions.setAttribute('aria-label','ECC window controls')
  function send(action){
    const start=performance.now();window.eccDiagnostic?.('DEBUG','Window','Dispatching frame.'+action+' to the desktop bridge.')
    try{
      host.postMessage('frame.'+action);window.eccDiagnostic?.('CONTEXT','Window','ECC posted a request to '+(action==='state'?'report the window state':action==='toggle'?'change the window size':action+' the window')+'. Check the window for the result.')
    }catch(error){
      window.eccDiagnostic?.('CONTEXT','Window','ECC could not confirm the window request. The current window state may be unchanged.');window.eccDiagnostic?.('ERROR','Window','Could not send the '+action+' request to the desktop host. Check the taskbar and window state before retrying.')
    }finally{
      window.eccDiagnostic?.('PERF','Window','Dispatching '+action+' to the desktop host.',performance.now()-start)
    }
  }
  function button(action,label,path){
    const b=document.createElement('button')
    b.type='button'
    b.setAttribute('aria-label',b.dataset.tip=label)
    b.innerHTML='<svg aria-hidden="true" viewBox="0 0 16 16"><path d="'+path+'"/></svg>'
    b.onclick=()=>send(action)
    actions.append(b)
    return b
  }
  button('minimize','Minimize ECC','M2 9h12')
  const square='M2 2h12v12H2Z'
  const toggle=button('toggle','Maximize ECC',square)
  button('close','Close ECC','M2 2l12 12M14 2L2 14')
  host.addEventListener('message',({data})=>{
    if(data?.type!=='desktop.frame'||typeof data.maximized!=='boolean')return
    if(!actions.isConnected){
      bar.classList.add('has-caption')
      mode.prepend(actions)
    }
    toggle.setAttribute('aria-label',toggle.dataset.tip=data.maximized?'Restore ECC':'Maximize ECC')
    toggle.querySelector('path').setAttribute('d',data.maximized?'M2 5h9v9H2ZM5 5V2h9v9h-3':square)
  })
  send('state')
}

// Browser-only fixtures and the native feed use the same header layout.
function plot(i){
  const color=['#16ecff','#d57cff','#32fba5','#df8cff','#10e9ff','#46ecff','#22efff','#ec79ff'][i]
  return '<svg class="plot" data-series="'+i+'" viewBox="0 0 159 100" preserveAspectRatio="none" aria-hidden="true"><polygon fill="'+color+'" opacity=".13"/><polyline fill="none" stroke="'+color+'" stroke-width="2" vector-effect="non-scaling-stroke" stroke-linejoin="round"/></svg>'
}
function renderMetricStrip(strip,nativeProfiles,plot){
  const metrics=[
    ['cpu','CPU','24%','54 °C'],
    ['ram','RAM','42 / 64 GB','66% used'],
    ['gpu','GPU','16% · 58 °C','VRAM 6 / 16 GB'],
    ['net','Network','↓ 21 MiB/s','↑ 8 MiB/s'],
    ['disk','Disk free','','','disk'],
    ['people','Players','14','Online'],
    ['Discord','Bot & AI','Bot online','2 / 5 AI online','agent']
  ]
  strip.innerHTML=metrics.map(([glyph,label,value,extra,picker],i)=>{
    if(nativeProfiles){value='—';extra=i===5?'Online':'Unavailable';if(i===6)picker=null}
    const info='<b>'+ico(glyph)+label+(picker?'<small aria-hidden="true">⌄</small>':'')+'</b><span>'+value+'</span><span>'+extra+'</span>'
    const content=picker?'<button id="'+picker+'-picker" aria-expanded="false" aria-controls="'+picker+'-menu">'+info+'</button><div class="meter-menu" id="'+picker+'-menu" hidden></div>':info
    return '<div class="metric'+(glyph==='net'?' network-meter':'')+'">'+content+(i<6?plot(i):'')+'</div>'
  }).join('')
}
function connectLanDesktop(strip,detail,mode,lan){
  document.documentElement.classList.add('lanDesktop')
  const menu=document.createElement('details'),summary=document.createElement('summary')
  const label=document.createElement('strong'),actions=document.createElement('div')
  menu.id='accountMenu'
  actions.id='sessionBar'
  summary.setAttribute('aria-label','LAN account')
  menu.append(summary,actions)
  mode.replaceChildren(label,menu)
  const buttons={}
  for(const [id,name,method] of [
    ['personal','My account','account'],['manage','Users & permissions','users'],
    ['overview','Dashboard','overview'],['fullscreen','Fullscreen','fullscreen'],
    ['exitReview','Close ECC…','closeHost'],['disconnect','Sign out','disconnect']
  ]){
    const button=buttons[id]=document.createElement('button')
    button.id=id
    button.textContent=name
    button.hidden=true
    button.onclick=()=>{menu.open=false;lan[method]()}
    actions.append(button)
  }
  menu.hidden=true
  document.addEventListener('pointerdown',e=>{if(!menu.contains(e.target))menu.open=false})
  document.addEventListener('keydown',e=>{
    if(menu.open&&e.key==='Escape'){e.stopImmediatePropagation();menu.open=false;summary.focus()}
  },true)
  document.addEventListener('fullscreenchange',()=>buttons.fullscreen.textContent=document.fullscreenElement?'Exit fullscreen':'Fullscreen')
  const meter=connectPerformanceHeader(strip,detail,{series,outbound:outboundSeries,paint:paintPlots})
  const avatars={user:'👤',fox:'🦊',owl:'🦉',wolf:'🐺',star:'⭐',moon:'🌙'}
  let skew,lastTime=0,scope
  const update=(node,value)=>{if(node.textContent!==value)node.textContent=value}
  lan.onMetrics=data=>{
    if(!data)return
    const {username,role,canManage,metrics,servers=[],uptimeSec,avatar}=data
    update(label,username+' · '+role)
    update(summary,(Object.hasOwn(avatars,avatar)?avatars[avatar]:(avatar||username).slice(0,2).toUpperCase())+' Account')
    menu.hidden=false
    buttons.personal.hidden=buttons.overview.hidden=buttons.disconnect.hidden=false
    buttons.manage.hidden=!canManage
    buttons.exitReview.hidden=role!=='Owner'
    buttons.fullscreen.hidden=!document.fullscreenEnabled
    update(document.getElementById('listenerStatus'),'LAN · '+role)
    update(document.getElementById('elapsed'),Number.isFinite(uptimeSec)?'ECC uptime   '+duration(uptimeSec):'')
    document.body.classList.toggle('compact',!!data.compact)
    lan.applyTheme?.(data.theme)
    const key=JSON.stringify([username,role,!!metrics,servers.map(s=>s.prefix).sort()])
    const now=Date.now(),offset=Number.isFinite(metrics?.sampledAt)?now-metrics.sampledAt:null
    if(scope!==key||offset!=null&&skew!=null&&Math.abs(offset-skew)>6000){
      if(scope!==undefined){
        meter.reset()
        window.eccPerformance.resetBrowser()
        if(!perfPage.hidden)window.eccPerformance.mount(perfPage)
      }
      scope=key
      lastTime=0
      skew=undefined
    }
    for(const [i,card] of [...strip.children].entries())card.hidden=!metrics||(i>=5&&role!=='Owner')
    if(offset!=null)skew??=offset
    const samples=metrics?.samples||[]
    const rows=servers.map(({prefix,name,online,players,cpu,ram})=>({prefix,name,online,players,cpu,ram}))
    if(!samples.length||skew==null){
      if(strip.dataset.sample)meter.reset()
      if(metrics)for(const [i,k] of ['cpu','ram','gpu'].entries()){
        update(strip.children[i].querySelector('span'),Number.isFinite(metrics[k])?Math.round(metrics[k])+'%':'—')
      }
      window.eccPerformance.sample({time:now,servers:rows,host:{}})
      return
    }
    for(const point of samples){
      if(!Number.isFinite(point.time)||point.time<=lastTime)continue
      lastTime=point.time
      const sample={...point,time:point.time+skew,bot:metrics.bot,localAi:metrics.localAi}
      if(role!=='Owner')sample.players=null
      if(point.host)meter.receive({...sample,type:'performance.sample',eccDrive:point.disk?.drive})
      // Profile readings belong to this poll, never replay them as earlier history.
      if(point===samples.at(-1))sample.servers=rows
      window.eccPerformance.sample(sample)
    }
  }
  lan.ready.then(data=>{if(scope===undefined)lan.onMetrics(lan.state||data)},()=>{menu.hidden=true})
}
function buildHeader(){
  const bar=document.querySelector('header')
  const strip=document.querySelector('#metrics')
  const [version,simulation]=bar.querySelectorAll('span')
  if(nativeProfiles)simulation.textContent='Local processes'
  bar.classList.toggle('native-host',nativeProfiles)
  const title=bar.querySelector('h1')
  const brand=document.createElement('div')
  brand.className='brand'
  brand.append(bar.querySelector('img'),title,version)
  const mode=document.createElement('div')
  mode.className='preview-mode'
  mode.append(bar.querySelector('strong'),simulation)
  bar.replaceChildren(brand,strip,mode)
  if(!window.eccLan)attachShellCaption(bar,mode,window.chrome?.webview)
  renderMetricStrip(strip,nativeProfiles,plot)
  const detail=metricDetails(strip)
  if(window.eccLan)return connectLanDesktop(strip,detail,mode,window.eccLan)
  if(nativeProfiles)return connectPerformanceHeader(strip,detail)

  const disks=[
    {id:'C:',role:'ECC installation',free:320,total:1000,servers:1},
    {id:'D:',role:'Most servers',free:846,total:2000,servers:6},
    {id:'E:',role:'Backups',free:512,total:4000,servers:0}
  ]
  const diskMenu=bar.querySelector('#disk-menu')
  const diskButton=bar.querySelector('#disk-picker')
  const [line1,line2]=diskButton.querySelectorAll('span')
  const choices=[['Automatic','ECC + drive with the most servers'],...disks.map(d=>[d.id+' '+d.role,d.free+' GB free · '+d.servers+' server'+(d.servers===1?'':'s')])]
  const diskPlots=choices.map((_,i)=>series[4].map((v,j)=>i?Math.max(6,Math.min(90,v*.65+i*7+14*Math.sin(j*.41*i))):v))
  choices.forEach(([label,description],i)=>{
    const option=document.createElement('button')
    option.innerHTML='<b>'+label+'</b><span>'+description+'</span>'
    option.onclick=()=>{
      const drive=disks[i-1]
      line1.textContent=drive?drive.id+' '+drive.free+' GB free':'C: ECC · 320 GB'
      line2.textContent=drive?drive.servers+' server'+(drive.servers===1?'':'s')+' · '+drive.total/1000+' TB':'D: Servers · 846 GB'
      detail(4,drive?label+' · '+description:'Free space on the ECC drive and the drive hosting the most servers')
      for(const item of diskMenu.children)item.setAttribute('aria-pressed',String(item===option))
      series[4]=diskPlots[i]
      paintPlots()
      if(!diskMenu.hidden){closeMenus();diskButton.focus()}
    }
    diskMenu.append(option)
  })
  diskMenu.firstChild.click()
  const agents=[['Discord bot','Online'],['Hermes','Connected'],['Local LLM','Online'],['Grok','Offline'],['Claude','Offline'],['Codex','Offline']]
  bar.querySelector('#agent-menu').innerHTML=agents.map(([name,status])=>'<div>'+name+'<span class="'+status.toLowerCase()+'">'+status+'</span></div>').join('')
  const toggles=[diskButton,bar.querySelector('#agent-picker')]
  function closeMenus(){
    for(const button of toggles){
      button.setAttribute('aria-expanded','false')
      button.nextElementSibling.hidden=true
    }
  }
  for(const button of toggles){
    button.onclick=()=>{
      const menu=button.nextElementSibling
      const opening=menu.hidden
      closeMenus()
      menu.hidden=!opening
      button.setAttribute('aria-expanded',String(opening))
    }
  }
  document.addEventListener('pointerdown',e=>{
    if(!toggles.some(b=>b.parentElement.contains(e.target)))closeMenus()
  })
  document.addEventListener('focusin',e=>{
    if(!toggles.some(b=>b.parentElement.contains(e.target)))closeMenus()
  })
  document.addEventListener('keydown',e=>{
    const active=toggles.find(b=>!b.nextElementSibling.hidden)
    if(active&&e.key==='Escape'){
      e.stopImmediatePropagation()
      closeMenus()
      active.focus()
    }
  },true)
}

// One shared card, including tools created after startup and modal dialogs.
;(()=>{
  const card=document.createElement('aside')
  card.id='ecc-hint'
  card.setAttribute('role','tooltip')
  card.className='metric-detail ecc-hint'
  card.popover='manual'
  let owner,timer
  const observer=new MutationObserver(()=>paint())
  const log=(level,text,ms)=>window.eccDiagnostic?.(level,'Appearance',text,ms)
  function hide(){
    clearTimeout(timer)
    if(!owner)return
    observer.disconnect()
    const refs=owner.getAttribute('aria-describedby')?.split(/\s+/)
    if(refs?.includes(card.id)){
      const rest=refs.filter(v=>v!==card.id).join(' ')
      if(rest)owner.setAttribute('aria-describedby',rest)
      else owner.removeAttribute('aria-describedby')
    }
    if(card.matches(':popover-open'))card.hidePopover()
    card.remove()
    owner=null
  }
  function paint(){
    const start=performance.now()
    try{
      if(!owner?.isConnected)return hide()
      const label=owner.dataset.tip||owner.getAttribute('aria-label')
      const url=owner.matches('a[href]')?owner.href:''
      const text=[label,url].filter(Boolean).join('\n')
      if(!text)return hide()
      if(card.isConnected&&card.textContent===text)return
      card.textContent=text
      card.scrollTop=0
      if(!card.isConnected){
        ;(owner.closest('dialog[open]')||document.body).append(card)
        card.showPopover()
        card.classList.add('visible')
        owner.setAttribute('aria-describedby',[owner.getAttribute('aria-describedby'),card.id].filter(Boolean).join(' '))
        observer.observe(owner,{attributes:true,attributeFilter:['data-tip','aria-label','href']})
      }
      card.classList.toggle('long-hint',card.scrollHeight>card.clientHeight+1)
      const r=owner.getBoundingClientRect(),w=card.offsetWidth,h=card.offsetHeight
      card.style.left=Math.max(8,Math.min(innerWidth-w-8,r.left+(r.width-w)/2))+'px'
      card.style.top=Math.max(8,Math.min(innerHeight-h-8,r.bottom+h+18<=innerHeight?r.bottom+10:r.top-h-10))+'px'
    }catch{
      hide()
      log('ERROR','Could not display the ECC tooltip.')
    }finally{log('PERF','Displayed an ECC tooltip',performance.now()-start)}
  }
  function enter(e){
    if(e.pointerType==='touch'||e.buttons||card.contains(e.target))return
    const next=e.target.closest('[data-tip],a[href],button[aria-label],[role=button][aria-label]')
    if(next===owner)return
    // Opening a dialog can put its backdrop under a stationary pointer after
    // Tab has already focused a control. Keep that keyboard hint available.
    if(!next&&owner===document.activeElement&&owner?.matches(':focus-visible'))return
    hide()
    if(!next||next.closest('#metrics'))return
    owner=next
    timer=setTimeout(paint,280)
  }
  document.addEventListener('pointerover',enter,true)
  document.addEventListener('pointerout',e=>{
    if(owner===document.activeElement&&owner?.matches(':focus-visible'))return
    if(owner&&!owner.contains(e.relatedTarget)&&!card.contains(e.relatedTarget))hide()
  },true)
  document.addEventListener('focusin',e=>{if(e.target.matches(':focus-visible'))enter(e)},true)
  document.addEventListener('focusout',hide,true)
  document.addEventListener('keydown',e=>{
    if(e.key==='Escape')hide()
    if(owner===document.activeElement&&card.isConnected&&card.classList.contains('long-hint')&&
      !e.altKey&&!e.ctrlKey&&!e.shiftKey&&['PageDown','PageUp'].includes(e.key)){
      e.preventDefault()
      card.scrollTop+=(e.key==='PageDown'?1:-1)*Math.max(1,card.clientHeight-24)
    }
  },true)
  document.addEventListener('scroll',e=>{if(owner&&e.target.contains(owner))hide()},true)
  window.addEventListener('pointerdown',e=>{if(!card.contains(e.target))hide()},true)
  for(const event of ['resize','blur'])window.addEventListener(event,hide,true)
  log('DEBUG','Shared tooltip handlers registered.')
  log('CONTEXT','ECC hints are available on hover and keyboard focus.')
})()
;globalThis.eccScriptTrace?.('finish','header.js');

// The deferred header is shared by both entry documents. If the first
// script never loaded, it cannot report its own failure. Use the host's
// fixed vocabulary once here, without adding a timer or per-frame work.
if(typeof globalThis.eccScriptTrace!=='function'&&document.querySelector('script[src="diagnostics.js"]')){
  const elapsed=performance.now()
  const entries=[
    ['DEBUG','Interface startup','Emergency check · load diagnostics.js attempt=1'],
    ['CONTEXT','Interface startup','Could not load diagnostics.js · Normal interface diagnostics unavailable. Verify Desktop/Web/diagnostics.js on the server PC and reload ECC.'],
    ['ERROR','Interface failure','Desktop load diagnostics.js'],
    ['PERF','Interface startup','Time since navigation at emergency check · load diagnostics.js',elapsed]
  ]
  for(const [level,area,description,durationMs=0] of entries){
    try{
      // Load stage 1, diagnostics.js asset 21. Never send text to a LAN endpoint.
      if(level==='ERROR'&&window.eccLan?.interfaceFailure)window.eccLan.interfaceFailure(121,'startup','load')
      else if(!window.eccLan&&window.eccProfileStore&&window.chrome?.webview){
        window.chrome.webview.postMessage({type:'desktop.diagnostic',level,area,description,durationMs})
      }
    }catch{ /* A disconnected host must not prevent local evidence. */ }
    console.debug('[ECC]',level,area,description,durationMs)
  }
}
