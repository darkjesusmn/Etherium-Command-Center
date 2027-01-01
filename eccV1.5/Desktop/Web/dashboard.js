'use strict'
;globalThis.eccScriptTrace?.('start','dashboard.js');

// Share the process snapshot and clock with Server Control.
function buildDashboard(){
  const openProfile=(p,tool)=>{
    switchDesktop(p)
    if(tool)bringTool(tool)
  }
  const updateSide=buildOverviewSide($('#overviewSide'),profiles,openProfile)
  const missing=p=>!nativeProfiles&&p.id==='hy'&&!p.downloaded
  const ready=p=>!p.online&&(nativeProfiles?!serverLocked(p):p.id!=='hy'||(p.downloaded&&p.authorized))
  const menu=document.createElement('div')
  menu.id='serverActions'
  menu.popover='auto'
  document.body.append(menu)

  function confirmTargets(action,list,bulk=false){
    // Only the explicit fleet buttons include every profile for the
    // eligibility review. A row must keep its own target through dispatch.
    if(nativeProfiles)return confirmServers(action,list,bulk)
    if(!list.length)return
    const pending=list.map(p=>({p,pid:p.pid}))
    const players=list.reduce((n,p)=>n+p.players,0)
    $('dialog h2').textContent=action+' '+(list.length===1?list[0].name:list.length+' servers')+'?'
    $('dialog p').textContent=list.map(p=>(p.gameName??p.name)+' ['+p.prefix+']').join(', ')+'. '+
      (action==='Start'?'Only ready servers will start.':players+' simulated players will disconnect.')+' No real servers are affected.'
    $('#confirm').textContent=action
    dialog.returnValue='cancel'
    dialog.onclose=()=>{
      if(dialog.returnValue!=='ok')return
      for(const {p,pid} of pending){
        if(!profiles.includes(p)||pid!==p.pid||(action==='Start'?!ready(p):!p.online))continue
        lifecycle(action,p)
      }
    }
    dialog.showModal()
  }
  $('#startAll').onclick=()=>confirmTargets('Start',nativeProfiles?profiles:profiles.filter(ready),true)
  $('#stopAll').onclick=()=>confirmTargets('Stop',nativeProfiles?profiles:profiles.filter(p=>p.online),true)

  function showActions(p,trigger){
    if(menu.matches(':popover-open'))menu.hidePopover()
    menu.replaceChildren()
    const title=document.createElement('strong')
    title.textContent=(p.gameName??p.name)+' · '+p.prefix
    menu.append(title)
    const action=(name,glyph,run)=>{
      const b=button(menu,name,glyph,()=>{
        menu.hidePopover()
        run()
      })
      b.disabled=!run
    }
    action('Open desktop',p.id,()=>openProfile(p))
    for(const [name,glyph] of Object.entries({'Server Control':'Profiles','Server Manager':'manager','Server Commands':'commands','Profile Editor':'editor','Config Editor':'code','Log Explorer':'search'})){
      action(name,glyph,()=>openProfile(p,name))
    }
    const shortcut=p.special&&gameTools(p.id,p.setup?.editionId)[p.special]
    if(shortcut)action(p.special,shortcut,()=>openProfile(p,p.special))
    menu.append(document.createElement('hr'))
    if(nativeProfiles&&serverLocked(p)){
      action(p.shutdown?shutdownStage(p).label:serverBatch?'Operation in progress':'Checking server…','clock',null)
    }else if(p.online){
      action('Restart','refresh',()=>confirmTargets('Restart',[p]))
      action('Stop','stop',()=>confirmTargets('Stop',[p]))
    }else if(missing(p))action('Review manual setup','Profiles',()=>openProfile(p,p.special))
    else if(!ready(p))action('Authorize server','play',()=>{openProfile(p,'Server Control');startSelected()})
    else action('Start','play',()=>confirmTargets('Start',[p]))
    menu.showPopover()
    const r=trigger.getBoundingClientRect()
    menu.style.left=Math.max(6,r.right-menu.offsetWidth)+'px'
    menu.style.top=Math.max(6,Math.min(r.bottom+4,innerHeight-menu.offsetHeight-8))+'px'
    menu.querySelector('button').focus()
  }
  const rows=[]
  const runningTotal=$('#runningTotal'),playerTotal=$('#playerTotal')
  const startAll=$('#startAll'),stopAll=$('#stopAll')
  function setTip(node,tip){
    if(node.dataset.tip!==tip)node.dataset.tip=tip
  }
  function addRow(p){
    const row=$('#fleet').insertRow()
    const cells=Array.from({length:7},()=>row.insertCell())
    const open=button(cells[0],p.gameName??p.name,p.id,()=>openProfile(p))
    open.dataset.tip='Open '+p.name+' desktop'
    const label=document.createElement('small')
    open.append(label)
    const more=document.createElement('button')
    more.className='more'
    more.setAttribute('aria-label',p.name+' actions')
    more.setAttribute('aria-haspopup','true')
    more.textContent='•••'
    more.onclick=()=>showActions(p,more)
    cells[6].append(more)
    row.onclick=e=>{if(!e.target.closest('button'))openProfile(p)}
    const set=(node,text)=>{if(node.textContent!==text)node.textContent=text}
    return now=>{
      const seconds=Math.max(0,Math.floor((now-p.started)/1000))
      const uptime=(seconds>=86400?Math.floor(seconds/86400)+'d ':'')+
        (seconds>=3600?Math.floor(seconds/3600)%24+'h ':'')+Math.floor(seconds/60)%60+'m'
      const state=nativeProfiles?serverState(p):p.online?'Online':missing(p)?'Setup needed':'Stopped'
      const running=p.online&&(!nativeProfiles||headerStatusFresh(p,serverStatusError,now))
      set(label,p.profile+' ['+p.prefix+']')
      set(cells[1],state)
      setTip(cells[1],p.serverError||(!running?'':state.startsWith('Joinable')?'Joinable confirmed':'Joinability unverified'))
      set(cells[2],running?playerReading(p,now):'—')
      set(cells[3],running?measurement(p.cpu,'%'):'—')
      set(cells[4],running?measurement(p.ram,nativeProfiles?' GiB':' GB'):'—')
      set(cells[5],running&&p.started?uptime:'—')
      if(row.dataset.state!==state)row.dataset.state=state
    }
  }
  return now=>{
    while(rows.length<profiles.length)rows.push(addRow(profiles[rows.length]))
    const active=profiles.filter(p=>p.online)
    const running=serverStatusError||nativeProfiles&&profiles.some(p=>!headerStatusFresh(p,serverStatusError,now))?'Status unavailable':active.length+' / '+profiles.length+' running'
    const count=totalPlayers(),players=count+(count===1?' player':' players')
    if(runningTotal.textContent!==running)runningTotal.textContent=running
    if(playerTotal.textContent!==players)playerTotal.textContent=players
    const blocked=!profiles.length||!!(serverBatch||serverStatusError)
    const noStart=nativeProfiles?blocked:!profiles.some(ready)
    const noStop=nativeProfiles?blocked:!active.length
    if(startAll.disabled!==noStart)startAll.disabled=noStart
    if(stopAll.disabled!==noStop)stopAll.disabled=noStop
    setTip(startAll,serverStatusError||(nativeProfiles?'Review eligibility and check each saved launch before starting':'Start all ready profiles'))
    setTip(stopAll,serverStatusError||(serverBatch?'See Operations for batch progress':'Review running servers and exclusions'))
    for(const update of rows)update(now)
    updateSide(now)
  }
}

function openFleetPerformance(){
  if(nativeProfiles)return showPerformance()
  // The file preview has no host sampler. Only this preview generates data.
  if(!perfPage.isConnected){perfPage.id='fleetPerformance';dashboard.before(perfPage)}
  showPerformance()
  const start=performance.now(),now=Date.now()
  const log=(level,message,ms)=>window.eccDiagnostic?.(level,'Performance preview',message,ms)
  log('DEBUG','Preparing simulated readings for the offline chart preview.')
  const disks=[{drive:'C:',free:320,mediaType:'SSD',busType:'NVMe'},
    {drive:'D:',free:846,mediaType:'SSD',busType:'SATA'},{drive:'E:',free:512,mediaType:'HDD',busType:'SATA'}]
  function sample(time,current){
    const wave=(speed,base,height)=>base+height*Math.sin(time/speed)
    const drives=disks.map((d,i)=>({...d,busy:wave(1800,11,8),read:wave(2400+i*130,22,12),write:wave(1600,6,3)}))
    const host={cpuName:'Simulated CPU',cpu:wave(8000,30,10)+wave(450,4,3),cpuTemp:54,
      ram:wave(21000,42,1.1),ramTotal:64,ramSpeedMts:6000,gpuName:'Simulated GPU',gpu:wave(4100,16,6),
      gpuTemp:58,gpuClockMhz:2100,vram:wave(13000,6,.6),vramTotal:16,vramClockMhz:1400,
      networkIn:wave(1500,21,13),networkOut:wave(1100,8,4),disks:drives}
    window.eccPerformance.sample({time,host,disk:drives[1],players:current?profiles.reduce((n,p)=>n+(p.online?p.players:0),0):null,
      servers:current?profiles.map(({prefix,name,online,started,cpu,ram,players})=>({prefix,name,online,started,cpu,ram,players})):[]})
  }
  let timer
  window.stopPreviewCharts=()=>{clearInterval(timer);window.stopPreviewCharts=null}
  try{
    if(!perfPage.dataset.simulated){
      for(let i=3599;i>0;i--)sample(now-i*500,false)
      perfPage.dataset.simulated='true'
    }
    sample(now,true)
    timer=setInterval(()=>{if(!document.hidden)sample(Date.now(),true)},500)
    log('CONTEXT','Offline preview shows example readings. No system sensors are queried.')
  }catch{log('CONTEXT','Sample graphs may be incomplete. Preview mode does not read system sensors.');log('ERROR','Could not prepare the offline graph preview. Reload the preview and reopen Performance.')}
  finally{log('PERF','Prepared simulated chart history',performance.now()-start)}
}

;globalThis.eccScriptTrace?.('finish','dashboard.js');
