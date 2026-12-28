'use strict'
;globalThis.eccScriptTrace?.('start','desktop.js');
// The host supplies percentages so Windows scaling and browser zoom remain
// independent. Only the page bounds change during a native window drag.
window.chrome?.webview?.addEventListener('message',({data})=>{
  if(data?.type!=='desktop.viewport')return
  const {width,height}=data
  if(![width,height].every(n=>Number.isFinite(n)&&n>0&&n<=100))return
  document.body.style.width=width===100?'':width+'vw'
  document.body.style.height=height===100?'':height+'dvh'
  window.dispatchEvent(new Event('ecc-viewport'))
})
{
  const portrait=document.querySelector('header img')
  portrait.addEventListener('error',()=>{
    // Settings, dialogs and Discord also use this local image source.
    portrait.alt='ECC'
    portrait.src='data:image/svg+xml,'+encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" width="96" height="96"><text x="48" y="59" fill="#5edaff" text-anchor="middle" font-family="Segoe UI" font-weight="bold" font-size="38">ECC</text></svg>')
    window.eccDiagnostic?.('CONTEXT','Desktop','Patch portrait unavailable. Using ECC text.')
  },{once:true})
  portrait.src=location.protocol==='file:'?'../../Config/Branding/patchy.png':'/branding/patch.png'
}
{
  // Use only fixed event descriptions and counters. Never forward exception
  // objects, stack traces, profile names, command text or captured output.
  const bursts=new Map()
  function sendDiagnostic(level,area,description,durationMs){
    if(window.eccLan)return window.eccLan.diagnostic(level,area,description,durationMs)
    if(!window.eccProfileStore)return console.debug('[ECC]',level,area,description,Math.round(durationMs))
    window.chrome.webview.postMessage({type:'desktop.diagnostic',level,area,description,durationMs})
  }
  function flushTimings(){
    for(const [area,entry] of bursts){
      clearTimeout(entry.timer)
      if(entry.count)try{
        sendDiagnostic('PERF',area,entry.count+' more samples. Total '+entry.sum.toFixed(1)+' ms. Slowest sample',entry.peak)
      }catch{}
    }
    bursts.clear()
  }
  window.addEventListener('pagehide',flushTimings)
  window.eccDiagnostic=(level,area,description,durationMs=0)=>{
    try{
      if(level==='PERF'&&durationMs<100&&['LiveLogs','Frame timing','Performance'].includes(area)){
        const entry=bursts.get(area)
        if(entry){
          entry.count++
          entry.sum+=durationMs
          entry.peak=Math.max(entry.peak,durationMs)
          return
        }
        bursts.set(area,{count:0,sum:0,peak:0,timer:setTimeout(flushTimings,5000)})
      }
      sendDiagnostic(level,area,description,durationMs)
    }catch{ /* Diagnostics must not trigger another error event. */ }
  }
  // diagnostics.js owns capture, fallback visibility and rejection reporting.
  // A second listener here used to report the same script failure twice.
  if(window.PerformanceObserver?.supportedEntryTypes?.includes('longtask')){
    new PerformanceObserver(list=>{
      let longest=0
      for(const entry of list.getEntries())longest=Math.max(longest,entry.duration)
      if(longest>=50)window.eccDiagnostic('PERF','Desktop','Long UI task',Math.round(longest))
    }).observe({type:'longtask',buffered:true})
  }
  // Observe one second of foreground startup as well as user interactions.
  // One shared callback, no ongoing idle polling or per-frame log writes.
  let sample=null
  function observeFrame(now){
    const s=sample
    if(!s)return
    const actual=performance.now()
    s.callbackMax=Math.max(s.callbackMax,actual-s.lastCallback)
    s.lastCallback=actual
    if(s.previous!=null){
      const gap=now-s.previous
      s.count++
      if(gap>16.67)s.late++
      s.max=Math.max(s.max,gap)
    }
    else s.first=Math.max(0,actual-s.start)
    s.previous=now
    if(now<s.until&&s.count<300){s.id=requestAnimationFrame(observeFrame);return}
    sample=null
    const peak=Math.max(s.callbackMax,s.max)
    if(peak>16.67)window.eccDiagnostic('PERF','Frame timing',
      (s.startup?'Startup':s.resize?'Resize':'Interaction')+' sample. First callback after '+Math.round(s.first)+' ms. '+s.late+' of '+s.count+' frame intervals exceeded 16.67 ms. Frame peak '+s.max.toFixed(1)+' ms, callback peak '+s.callbackMax.toFixed(1)+' ms. Longest wait',Math.round(peak*10)/10)
  }
  function beginSample(event){
    if(document.hidden)return
    if(!sample){
      const start=performance.now()
      sample={count:0,late:0,max:0,start,lastCallback:start,callbackMax:0,id:requestAnimationFrame(observeFrame)}
    }
    sample.resize ||= event.type==='resize'||event.type==='ecc-viewport'
    if(event.type==='startup')sample.startup=true
    sample.until=Math.max(sample.until||0,performance.now()+(event.type==='startup'?1000:350))
  }
  beginSample({type:'startup'})
  window.addEventListener('resize',beginSample)
  window.addEventListener('ecc-viewport',beginSample)
  window.addEventListener('click',beginSample,true)
  document.addEventListener('visibilitychange',()=>{
    if(document.hidden&&sample){cancelAnimationFrame(sample.id);sample=null}
  })
}
const $ = selector => document.querySelector(selector)
const desk = $('#desk'), feed = $('#feed'), dialog = $('dialog')
// Instances are keyed by profile prefix. Game identifiers select artwork and tools.
const nativeProfiles=window.eccProfileStore===true||!!window.eccLan
let serverBatch=0,serverPoll=null,serverStatusError=''
let serverLost=false,statusRetryAt=0,statusFailures=0
const gameTemplates=[
  ['mc','Minecraft','MC','Survival',8,20,8.7,'Java & Memory'],
  ['pz','Project Zomboid','PZ','Knox County',4,32,5.4,'Mods & Workshop'],
  ['vh','Valheim','VH','Meadows',2,10,2.8,'World Manager'],
  ['hy','Hytale','HY','Orbis',0,24,4.6,'Hytale Manager'],
  ['pw','Palworld','PW','Palpagos',3,32,7.2,'Palworld Server'],
  ['sf','Satisfactory','SF','Northern Forest',2,4,4.8,'Save Manager'],
  ['dz','7 Days to Die','DZ','Navezgane',3,8,5.5,'Telnet Console'],
  ['spt','SPT / Tushanka','SPT','Fika Co-op',2,6,6.1,'Fika Headless'],
  ['terraria','Terraria','TR','Terraria',0,16,0],
  ['rust','Rust','RS','Rust',0,16,0],
  ['ark','ARK','ARK','Ark',0,16,0]
].map(([id,name,prefix,profile,players,capacity,ram,special],index)=>({
  id,name,prefix,profile,players,capacity,ram,special,online:id!=='hy',auto:true,
  started:Date.now()-225420000/(index+1),pid:48216+index*21,cpu:22-index*2,
  save:Date.now()+262000+index*17000,restart:Date.now()+20234000-index*331000,
  windows:[],history:null
}))
// Only standalone browser previews use example servers. Native ECC can start empty.
const profiles=nativeProfiles?[]:gameTemplates.slice(0,8)
let sim=profiles[0]??{...gameTemplates[0],online:false,players:0}
const icon = id => id==='mc'?block:id==='custom'||gameTemplates.some(p=>p.id===id)?gameBadge(id)||gameBadge('custom'):ico(id)
document.querySelectorAll('[data-icon]').forEach(el=>el.insertAdjacentHTML('afterbegin',icon(el.dataset.icon)))
$('.tile').innerHTML=block
let tools={},shortcuts={}
const editorNames=['Profile Editor','Config Editor','Server Manager']
function button(parent, label, glyph, click){
  const b=document.createElement('button')
  b.innerHTML=icon(glyph)
  b.append(label)
  b.dataset.tip=click?label:label+' · outside the game desktop preview'
  b.disabled=!click
  if(click)b.onclick=click
  parent.append(b)
  return b
}
const dashboard=$('#dashboard')
const profilesPage=document.createElement('section')
profilesPage.id='profilesLibrary'
profilesPage.hidden=true
profilesPage.setAttribute('aria-label','Profiles Library')
dashboard.before(profilesPage)
let profilesNav
const perfPage=document.createElement('section')
perfPage.hidden=true
perfPage.setAttribute('aria-label','Performance')
if(nativeProfiles){perfPage.id='fleetPerformance';dashboard.before(perfPage)}
let perfNav
const opsPage=document.createElement('section')
opsPage.hidden=true
opsPage.id='operations'
opsPage.setAttribute('aria-label','Operations')
dashboard.before(opsPage)
let opsNav
const discordPage=document.createElement('section')
discordPage.hidden=true
discordPage.id='discord'
discordPage.setAttribute('aria-label','Discord')
dashboard.before(discordPage)
let discordNav,discordState
const agentPage=document.createElement('section')
agentPage.hidden=true
agentPage.id='agents'
agentPage.setAttribute('aria-label','AI Agents')
dashboard.before(agentPage)
const settingsPage=document.createElement('section')
settingsPage.id='globalSettings'
settingsPage.hidden=true
dashboard.before(settingsPage)
let settingsNav,agentNav
const home=button($('nav'),'Dashboard','Dashboard',()=>showDashboard())
for(const label of ['Performance','Profiles','Operations','Discord','AI Agents','Settings']){
  const navButton=button($('nav'),label,label==='Settings'?'settings':label,label==='Performance'?()=>{
    if(nativeProfiles)return showPerformance()
    openFleetPerformance()
  }:label==='Profiles'?showProfiles:label==='Operations'?showOperations:
    label==='Discord'?showDiscord:label==='AI Agents'?showAgents:()=>{
      if(window.eccLan?.openSection){showSection(settingsNav,settingsPage);if(window.eccLan.openSection(settingsPage,'Settings'))return}
      window.eccSettings.mount(settingsPage)
    })
  if(label==='Settings')settingsNav=navButton
  if(label==='Profiles')profilesNav=navButton
  if(label==='AI Agents')agentNav=navButton
  if(label==='Discord')discordNav=navButton
  if(label==='Performance')perfNav=navButton
  if(label==='Operations')opsNav=navButton
}
function showSection(nav,section){
  leaveSection()
  dashboard.hidden=desk.hidden=true
  for(const item of $('nav').querySelectorAll('[aria-current]')){
    item.classList.remove('current')
    item.removeAttribute('aria-current')
  }
  nav.classList.add('current')
  nav.setAttribute('aria-current','page')
  section.hidden=false
}
function showAgents(){
  showSection(agentNav,agentPage)
  if(window.eccLan?.openSection?.(agentPage,'AI Agents'))return
  window.eccAgents.mount(agentPage)
  window.eccDiagnostic('CONTEXT','AI Agents','Opened the AI Agents workspace. Tool access requires a separate desktop grant.')
}
function showProfiles(){
  showSection(profilesNav,profilesPage)
  if(window.eccLan?.openSection?.(profilesPage,'Profiles'))return
  window.eccProfilesLibrary.mount()
}
function showDiscord(){
  showSection(discordNav,discordPage)
  if(window.eccLan?.openSection?.(discordPage,'Discord')){showLogs('Discord');return}
  window.eccDiscord.mount(discordPage,profiles)
  showLogs('Discord')
  window.eccDiagnostic('CONTEXT','Discord','Opened Discord workspace')
}
function showOperations(){
  showSection(opsNav,opsPage)
  if(window.eccLan?.openSection?.(opsPage,'Operations'))return
  window.eccOperations.mount(opsPage,profiles)
  window.eccDiagnostic('CONTEXT','Operations','Opened operations queue')
}
function showPerformance(prefix){
  showSection(perfNav,perfPage)
  window.eccPerformance.mount(perfPage,prefix)
  window.eccDiagnostic?.('CONTEXT','Performance',prefix?'Opened server history':'Opened host history')
}
function leaveSection(){
  if(!nativeProfiles)window.stopPreviewCharts?.()
  window.eccPerformance?.leave()
  if(!agentPage.hidden&&!window.eccLan)window.agentRequest('Close').catch(()=>{})
  for(const page of [settingsPage,agentPage,discordPage,opsPage,perfPage,profilesPage]){
    if(!page.hidden)page.hidden=true
  }
  for(const item of [profilesNav,opsNav,perfNav,discordNav,agentNav,settingsNav]){
    item.classList.remove('current')
    item.removeAttribute('aria-current')
  }
}
$('nav').append(document.createElement('hr'))
// Let the browser finish layout before deciding if a newly selected button
// needs to scroll. Switching views must not synchronously lay out both panes.
const revealSelection=new IntersectionObserver(entries=>{
  for(const entry of entries){
    const item=entry.target
    revealSelection.unobserve(item)
    if(entry.intersectionRatio<.99&&item.matches('.current,.selected')&&entry.boundingClientRect.width)
      item.scrollIntoView({block:'nearest',inline:'nearest'})
  }
},{threshold:.99})
// Share one decoded scene per game. Keeping the SVG paths out of the desktop
// DOM also keeps them out of the style/layout pass when switching profiles.
const desktopScenes=new Map(),pendingScenes=new Set()
let sceneIdle=0
function desktopScene(id){
  if(desktopScenes.has(id))return desktopScenes.get(id)
  const started=performance.now()
  const svg=gameArt(id)
  if(!svg&&id!=='custom')return desktopScene('custom')
  const image=new Image()
  image.alt=''
  image.decoding='async'
  image.onload=()=>{
    window.eccDiagnostic?.('PERF','Desktop','Loaded a cached game background.',performance.now()-started)
    // A decoded SVG is still vector work on every attach. Share one
    // raster per bundled game across profiles, never one per window.
    if(!window.requestIdleCallback)return
    let waits=0
    const prepare=deadline=>{
      if(desktopScenes.get(id)!==image)return
      if(deadline.timeRemaining()<4){
        if(++waits<12)requestIdleCallback(prepare)
        return
      }
      const begin=performance.now()
      try{
        const canvas=document.createElement('canvas')
        canvas.width=1400
        canvas.height=600
        canvas.setAttribute('aria-hidden','true')
        const ctx=canvas.getContext('2d',{willReadFrequently:true})
        if(!ctx)throw Error()
        ctx.drawImage(image,0,0,1400,600)
        desktopScenes.set(id,canvas)
        if(image.isConnected)image.replaceWith(canvas)
        window.eccDiagnostic?.('CONTEXT','Desktop','Prepared the shared game background for future visits.')
      }catch{
        window.eccDiagnostic?.('CONTEXT','Desktop','The desktop will keep the original vector background because its cached copy is unavailable.');window.eccDiagnostic?.('ERROR','Desktop','Could not cache the wallpaper. Keeping the vector image. Reopen the profile and verify the background.')
      }finally{
        window.eccDiagnostic?.('PERF','Desktop','Rendered the shared background.',performance.now()-begin)
      }
    }
    requestIdleCallback(prepare)
  }
  image.onerror=()=>{
    window.eccDiagnostic?.('ERROR','Desktop','Could not decode the background image. Using the original vector scene.')
    const holder=document.createElement('div')
    holder.innerHTML=svg
    const fallback=holder.firstElementChild
    if(!fallback)return
    desktopScenes.set(id,fallback)
    if(image.isConnected)image.replaceWith(fallback)
  }
  image.src='data:image/svg+xml;charset=utf-8,'+encodeURIComponent(svg)
  desktopScenes.set(id,image)
  return image
}
function prepareScene(){
  sceneIdle=0
  const id=pendingScenes.values().next().value
  pendingScenes.delete(id)
  if(!desktopScenes.has(id)){
    window.eccDiagnostic?.('DEBUG','Desktop','Preparing one game background while the interface is idle.')
    desktopScene(id)
  }
  // Chromium can dispatch several idle periods before one presentation.
  // Never enqueue the whole library's image decodes before the next frame.
  if(pendingScenes.size)sceneIdle=requestAnimationFrame(()=>{
    sceneIdle=requestIdleCallback(prepareScene)
  })
}
function addProfileNav(p){
  if(p.id!=='mc'&&typeof requestIdleCallback==='function'&&!desktopScenes.has(p.id)){
    pendingScenes.add(p.id)
    if(!sceneIdle)sceneIdle=requestIdleCallback(prepareScene)
  }
  p.nav=button($('nav'),p.setup?p.prefix:p.name,p.id,()=>switchDesktop(p))
  const caption=document.createElement('span')
  caption.textContent=p.nav.lastChild.textContent
  p.nav.lastChild.replaceWith(caption)
  p.nav.className='game'
  p.nav.dataset.tip=p.name+' · '+p.profile
  p.nav.setAttribute('aria-label',p.prefix&&!p.name.endsWith('['+p.prefix+']')?p.name+' ['+p.prefix+']':p.name)
  updateProfileIndicator(p,Date.now())
}
function updateProfileIndicator(p,now){
  if(!p.nav)return
  const state=p.shutdown?shutdownStage(p).failed?'Attention':'Pending':p.pending?'Pending':nativeProfiles&&!headerStatusFresh(p,serverStatusError,now)?'Unknown':
    p.online?'Running':p.recoveryDue?'Pending':p.serverError?'Attention':'Offline'
  const count=nativeProfiles&&headerStatusFresh(p,serverStatusError,now)?confirmedPlayerCount(p,now):null
  const value=count==null?'—':String(count)
  const roster=p.tools?.roster
  if(roster?.players&&(performance.now()>=roster.until||count!=null&&p.playersObserved>=roster.received&&count!==roster.players.length)){
    delete p.tools.roster
    if(p.tools.playerPanel)p.tools.playerPanel.rosterChanged=true
  }
  // Profile switches temporarily detach the window. Refresh its names on
  // return even if the process is unchanged and the count is already current.
  const panel=p.tools?.playerPanel
  if(panel?.rosterChanged&&panel.body.isConnected&&!panel.busy){
    panel.rosterChanged=false
    panel.paint()
  }
  const heading=p.tools?.playerHeading
  if(heading?.isConnected&&heading.dataset.currentPlayers!==value){
    heading.dataset.currentPlayers=value
    heading.textContent='Online players · '+value
  }
  if(p.nav.dataset.state===state&&p.nav.dataset.currentPlayers===value)return
  p.nav.dataset.currentPlayers=value
  p.nav.dataset.state=state
  p.nav.setAttribute('aria-description',state+(count==null?'':' · '+count+' online'))
}
profiles.forEach(addProfileNav)
let control=$('#control')
function updateToolShortcut(w,state){
  const name=w.dataset.name,b=shortcuts[name]
  if(!b)return
  b.dataset.state=state
  b.setAttribute('aria-pressed',String(state==='open'))
  b.dataset.tip=name+' · '+state
  b.setAttribute('aria-label',b.dataset.tip)
}
// Each control stays with its profile's windows. Keep its shortcuts with it
// so switching games doesn't reparse every SVG or rebind control actions.
const desktopBindings=new WeakMap()
function buildShortcuts(){
  tools=desktopTools(sim)
  shortcuts={}
  const fragment=document.createDocumentFragment()
  for(const [name,glyph] of Object.entries(tools)){
    const shortcut=button(fragment,name,glyph,event=>{
      const keyboard=event?.detail===0&&document.activeElement===shortcut
      openTool(name)
      // Keep an editor's own initial focus if it already took the keyboard.
      if(keyboard&&document.activeElement===shortcut){
        for(const panel of desk.querySelectorAll('.window:not([hidden])')){
          if(panel.dataset.name===name)panel.querySelector('.winhead button')?.focus({preventScroll:true})
        }
      }
    })
    const square=document.createElement('span')
    square.append(shortcut.firstChild)
    shortcut.prepend(square)
    shortcut.setAttribute('aria-pressed',String(sim.windows.some(w=>w.dataset.name===name&&!w.hidden)))
    shortcuts[name]=shortcut
    const app=sim.windows.find(w=>w.dataset.name===name&&w.classList.contains('window'))
    if(app)updateToolShortcut(app,app.hidden?'minimized':'open')
  }
  const sections={mc:['Items'],pz:['Items','Vehicles','Modded'],hy:['Items']}[sim.id]
  if(sections){
    const trigger=shortcuts['Server Commands']
    trigger.dataset.tip+=' · Right-click for spawners'
    trigger.oncontextmenu=e=>{
      e.preventDefault()
      const menu=document.createElement('div')
      menu.className='spawnMenu'
      menu.popover='auto'
      for(const section of sections)button(menu,section,section==='Vehicles'?'car':'pack',()=>{
        menu.hidePopover()
        bringTool(Object.keys(commandApps).find(name=>commandApps[name]===section))
      })
      const rect=trigger.getBoundingClientRect()
      menu.style.left=rect.right+'px'
      menu.style.top=rect.top+'px'
      menu.ontoggle=()=>{if(!menu.matches(':popover-open'))menu.remove()}
      document.body.append(menu)
      menu.showPopover()
    }
  }
  $('#shortcuts').replaceChildren(fragment)
  desktopBindings.set(control,{tools,shortcuts})
  window.eccCustomize.mount(false,true)
}
$('#collapse').onclick=()=>{
  const collapsed=document.body.classList.toggle('collapsed')
  $('#collapse').setAttribute('aria-expanded',String(!collapsed))
  $('#collapse').dataset.tip=collapsed?'Restore live logs':'Minimize live logs'
  $('#collapse').setAttribute('aria-label',$('#collapse').dataset.tip)
  if(!collapsed)followLatest()
}
let seed=73
function random(){ seed=(seed*16807)%2147483647; return seed/2147483647 }
const series=Array.from({length:8},(_,i)=>nativeProfiles?[]:Array.from({length:54},(_,j)=>i===5?10+Math.floor(j/13)*12:39+9*Math.sin(j*.24+i)+random()*(i===1?9:32)))
// Keep the two network directions independent, including gaps in either feed.
const outboundSeries=nativeProfiles?[]:series[3].map((v,j)=>v*(.38+.25*Math.sin(j*.36)))
// Switching desktops does not change host samples. Keep the header's
// existing animation until telemetry or the selected drive changes.
let headerPlotsReady=false
function paintPlots(serverOnly=false){
  if(document.hidden)return
  const header=(!headerPlotsReady||serverOnly!==true)&&!document.body.classList.contains('pf-active')
  const paint=svg=>{
    const index=Number(svg.dataset.series),samples=series[index]
    window.eccGraphs.paint(svg,samples,!nativeProfiles||[0,1,2,4,6].includes(index)?100:null,index===3?outboundSeries:undefined)
  }
  if(header){$('#metrics').querySelectorAll('.plot').forEach(paint);headerPlotsReady=true}
  if(!desk.hidden&&!control.hidden)control.querySelectorAll('.plot').forEach(paint)
}
buildHeader()
const fields=[['people','Players'],['clock','Uptime'],['terminal','PID'],['cpu','CPU'],['ram','RAM'],['refresh','Auto-restart'],['save','Next save'],['clock','Restart countdown']]
let values=fields.map(([glyph,name],i)=>{
  const row=document.createElement('div')
  row.className='row'
  row.innerHTML=ico(glyph)+name+'<span></span>'+(i===3||i===4?plot(i+3):'')
  $('#readings').append(row)
  return row.querySelector('span')
})
values[5].innerHTML='<button id="automatic" role="switch" aria-label="Auto-restart" aria-checked="true"></button>'
const origin=Date.now()
const shutdownPane=document.createElement('section')
shutdownPane.className='stop-progress'
shutdownPane.hidden=true
shutdownPane.setAttribute('aria-label','Shutdown progress')
shutdownPane.innerHTML='<strong></strong><span></span><small></small>'
control.querySelector('#readings').before(shutdownPane)
const controlTemplate=control.cloneNode(true)
sim.windows=[control]
let originalArt=$('#wallpaper').firstElementChild
// Rasterize the static landscape once. Replaying its thousands of SVG paths
// during the first GPU-composited window animation can stall the desktop.
function cacheLandscape(){
  const image=originalArt
  if(!image.naturalWidth)return
  const canvas=document.createElement('canvas')
  canvas.width=1920
  canvas.height=853
  const ctx=canvas.getContext('2d',{willReadFrequently:true})
  if(!ctx)return
  try{ctx.drawImage(image,0,0,canvas.width,canvas.height)}
  catch{return} // Keep the original SVG if the renderer cannot draw it.
  image.replaceWith(canvas)
  originalArt=canvas
}
if(originalArt.complete)cacheLandscape()
else originalArt.addEventListener('load',cacheLandscape,{once:true})
function measureNavigation(began,view,showTiles=false){
  if(document.hidden)return
  // Commit the destination, server actions and chat target immediately. Let
  // WebView2 size the new desktop before laying out tiles and readings.
  // An observer fires after layout even for clicks delivered before a frame.
  const tiles=showTiles&&!document.activeElement?.matches('nav button:focus-visible')?$('#shortcuts'):null
  const readings=tiles&&!control.hidden?control.querySelector('#readings'):null
  if(tiles){
    if(readings)readings.style.contentVisibility='hidden'
    tiles.style.contentVisibility='hidden'
    new ResizeObserver((_,observer)=>{
      observer.disconnect()
      requestAnimationFrame(()=>{
        // Restore only the captured nodes without moving keyboard focus.
        if(readings)readings.style.removeProperty('content-visibility')
        tiles.style.removeProperty('content-visibility')
        window.eccDiagnostic?.('PERF','Desktop','Released secondary layout for the '+view+' after sizing the workspace.',performance.now()-began)
      })
    }).observe(document.documentElement)
  }
  if(!window.eccDiagnostic)return
  const prepared=performance.now()
  window.eccDiagnostic('PERF','Desktop','Prepared the '+view+' before painting.',prepared-began)
  requestAnimationFrame(()=>{
    if(document.hidden)return
    const elapsed=performance.now()-began
    if(elapsed>1000/60)window.eccDiagnostic('PERF','Desktop',
      'Opening the '+view+' exceeded one 60 FPS frame. Handler took '+(prepared-began).toFixed(1)+' ms. Total to next frame callback',elapsed)
  })
}
function switchDesktop(next){
  const began=performance.now()
  // A direct profile switch or a restored tool can hand focus to a shortcut
  // in this same task. Keep its buttons available without waiting for paint.
  const fromDashboard=!dashboard.hidden
  leaveSection()
  dashboard.hidden=true
  desk.hidden=false
  home.classList.remove('current')
  home.removeAttribute('aria-current')
  if(next===sim&&next.nav.hasAttribute('aria-current'))return
  window.eccDiagnostic?.('DEBUG','Desktop','Preparing the selected server desktop and restoring its windows.')
  const reuse=sim===next&&shortcuts['Server Control']?.isConnected
  if(sim!==next){
    sim.windows=[...desk.querySelectorAll(':scope > .window,:scope > #control')]
    for(const w of sim.windows)w.remove()
    sim.history=series.slice(6)
    sim.nav?.classList.remove('current')
    sim.nav?.removeAttribute('aria-current')
    sim=next
    series.splice(6,2,...(sim.history||(nativeProfiles?[[],[]]:[sim.cpu*2,sim.ram*5].map(v=>Array.from({length:54},()=>sim.online?v+random()*8:0)))))
    if(!sim.windows.length)sim.windows=[controlTemplate.cloneNode(true)]
    desk.append(...sim.windows)
    control=$('#control')
    values=[...$('#readings').querySelectorAll('.row > span')]
  }
  sim.nav.classList.add('current')
  sim.nav.setAttribute('aria-current','page')
  revealSelection.observe(sim.nav)
  desk.setAttribute('aria-label',sim.name+' desktop')
  desk.dataset.game=sim.id
  $('#gameTitle').textContent=sim.gameName??sim.name
  if(sim.id==='mc'){
    if($('#wallpaper').firstElementChild!==originalArt)$('#wallpaper').replaceChildren(originalArt)
  }
  else {
    const scene=desktopScene(sim.id)
    if($('#wallpaper').firstElementChild!==scene)$('#wallpaper').replaceChildren(scene)
  }
  const bindings=desktopBindings.get(control)
  if(!bindings){
    shortcuts={}
    $('.tile').innerHTML=icon(sim.id)
    bindControl()
  }else if(!reuse){
    tools=bindings.tools
    shortcuts=bindings.shortcuts
    $('#shortcuts').replaceChildren(...Object.values(shortcuts))
  }
  updateDisplayText($('#identity h3'),sim.gameName??sim.name)
  refreshJoinInfo(sim,control)
  window.eccLayout.applyDesktop(sim)
  if(bindings)window.eccCustomize.mount(reuse,!reuse)
  else buildShortcuts()
  if(sim.stateChanged){
    notifyState(sim)
    for(const panel of desk.querySelectorAll('.gt'))panel.refreshTool?.(sim)
    sim.stateChanged=false
  }
  // The window observer measures panels together before paint. Measuring
  // them here would force layout with the old log rows and composer size.
  showLogs(sim.name)
  filterLogs()
  display(true)
  window.eccDiagnostic?.('CONTEXT','Desktop',channel===sim.name?'Opened the server desktop and selected its live output.':'Opened the desktop with Program logs while the server feed is unavailable.')
  measureNavigation(began,'server desktop',fromDashboard&&!reuse&&sim.windows.length===1&&!control.hidden)
}
const pad=n=>String(n).padStart(2,'0')
function duration(seconds){
  const n=Math.max(0,Math.floor(seconds))
  return [Math.floor(n/3600),Math.floor(n/60)%60,n%60].map(pad).join(':')
}
function updateDisplayText(node,value){
  const text=value==null?'':String(value)
  if(node.textContent!==text)node.textContent=text
}
// The worker owns completion. A local countdown is only informational.
function shutdownStage(p){
  const s=p.shutdown
  if(!s)return null
  const failed=['timeout','failed','launcher'].includes(s.phase)
  const label=({launcher:'Offline · Launcher open',saving:'Saving before shutdown',waiting:'Waiting for exit',timeout:'Exit unconfirmed',failed:'Stop failed'})[s.phase]||'Stopping'
  const elapsed=Math.max(0,Math.floor(Number(s.elapsed)||0))
  const remaining=Math.max(0,Math.ceil((Number(s.seconds)||0)-elapsed))
  const clock=duration(elapsed)+' elapsed'+(failed||!s.seconds?'':remaining?' · '+duration(remaining)+' left':' · Checking exit…')
  const detail=s.message||(failed?'Check the game and launcher before retrying.':'Waiting for the server worker to confirm shutdown.')
  return {label,clock:s.phase==='launcher'?'':clock,detail,failed}
}
async function refreshJoinInfo(p,panel){
  const box=panel.querySelector('.joinInfo')
  if(!box)return
  const output=box.querySelector('div'),button=box.querySelector('button')
  // The LAN status contract excludes addresses, ports and join passwords.
  if(window.eccLan){
    button?.remove()
    output.textContent='Connection details are available in ECC on the server PC.'
    return
  }
  button.onclick=()=>refreshJoinInfo(p,panel)
  if(button.disabled)return
  button.disabled=true
  button.textContent='↻'
  button.setAttribute('aria-label','Refresh player connection details')
  output.textContent='Reading game settings…'
  try{
    const info=nativeProfiles?await window.profileMaintenance(p,'join','inspect'):
      {addresses:['192.0.2.10'],port:p.setup?.port||previewProfileDefaults(p.id,p.prefix,p.profile,p.capacity).port,source:'Preview example',joinPassword:'Example only'}
    output.replaceChildren()
    function line(label,value){
      const row=document.createElement('p'),data=document.createElement('b')
      data.textContent=value
      row.append(label,data);output.append(row)
      if((label==='LAN'||label==='Public')&&!value.endsWith(':?')){
        const copy=document.createElement('button')
        copy.type='button';copy.textContent='Copy address'
        copy.addEventListener('click',async()=>{
          const began=performance.now()
          window.eccDiagnostic?.('DEBUG','Profiles','Copying the selected player endpoint.')
          try{
            await navigator.clipboard.writeText(value)
            copy.textContent='Copied'
            window.eccDiagnostic?.('CONTEXT','Profiles','Copied address only. Password excluded.')
          }catch{
            copy.textContent='Select address manually'
            window.eccDiagnostic?.('ERROR','Profiles','Clipboard unavailable. Select the player address and copy it manually.')
          }finally{window.eccDiagnostic?.('PERF','Profiles','Copy player address',performance.now()-began)}
        })
        row.append(copy)
      }
    }
    if(info.apiOnly){
      line('Access',info.localOnly?'Host PC only':'SPT API only')
      output.append('Check http.json and Fika multiplayer settings. The API port is not a player invitation.')
      return
    }
    if(info.localOnly){
      line('Access','Host PC only')
      line('Game port',info.port||'Unknown')
      const hint=document.createElement('small')
      hint.textContent='SPT is configured for local connections. Review the bind address in http.json only if you want LAN play.'
      output.append(hint)
      return
    }
    if(info.publicHost&&info.publicPort)line('Public',info.publicHost+':'+info.publicPort)
    for(const ip of info.addresses)line('LAN',ip+':'+(info.port||'?'))
    if(!info.addresses.length)line('Game port',info.port||'Unknown')
    line('Join password',info.joinPassword)
    const source=document.createElement('small')
    source.textContent=info.source+(info.addresses.length?'':' · No matching LAN address')
    output.append(source)
    const help=document.createElement('details'),title=document.createElement('summary')
    title.textContent='Invite a friend'
    const steps={mc:'Java Edition → Multiplayer → Direct Connection. For Bedrock use Servers → Add Server and enter the port separately.',vh:'Join Game → Add server. Enter the world password when prompted.',pz:'Join → Favorites → Add server. Enter address and port separately.',pw:'Join Multiplayer Game → enter address and port → Connect.',hy:'Servers → Direct Connect. Sign in before joining.',sf:'Server Manager → Add Server. Enter address and game port.',dz:'Join a Game → Connect to IP. Enter address and port separately.',terraria:'Multiplayer → Join via IP. Choose a character, then enter the address and port.',rust:'Open the F1 console and type client.connect followed by the address and port.',ark:'Use Join Game and search for the server in the matching ARK edition.'}
    help.append(title,steps[p.id]||'Use the game’s dedicated server connection menu.',document.createElement('br'),'On the same network use the LAN address for your adapter. Outside players need a reachable public endpoint. Match game versions and required mods. If refused, check readiness, game port, firewall and access list. Never share admin credentials.')
    output.append(help)
  }catch(error){
    const reason=/^Join lookup (failed|timed out)\./.test(error.message)?error.message:'Join lookup failed. Check the profile and folder permissions.'
    output.textContent='['+p.prefix+'] '+reason
    button.textContent='Retry'
    button.setAttribute('aria-label','Retry player connection lookup for '+p.prefix)
  }
  finally{button.disabled=false}
}
function display(serverOnly=false){
  window.eccUpdateExitNotice?.()
  const stage=shutdownStage(sim)
  const now=Date.now()
  for(const p of profiles)updateProfileIndicator(p,now)
  if(!profilesPage.hidden)window.eccProfilesLibrary?.update()
  if(nativeProfiles){
    for(const p of profiles){
      if(p.players!=null&&(!headerStatusFresh(p,serverStatusError,now)||confirmedPlayerCount(p,now)===null))p.players=null
    }
  }
  if(!window.eccLan)updateDisplayText($('#elapsed'),'ECC uptime   '+duration((now-origin)/1000))
  const operationStatus=$('#operationStatus')
  const current=stage?sim:profiles.find(p=>p.shutdown)
  const progress=current&&shutdownStage(current)
  const summary=progress?[current.prefix,progress.label,progress.clock].filter(Boolean).join(' · '):''
  updateDisplayText(operationStatus,serverLost?'Server Control disconnected · See Program logs':serverStatusError?'Checking server status again…':summary||(serverBatch?'Server actions in progress':profiles.find(p=>p.pending)?.pending||''))
  const hint=serverStatusError||progress?.detail||''
  if(operationStatus.dataset.tip!==hint)operationStatus.dataset.tip=hint
  if(document.body.classList.contains('ecc-shutting-down')){
    const msg=summary?summary+'\n'+hint:'Shutting down ECC · Waiting for confirmation…'
    if(document.body.dataset.exitProgress!==msg)document.body.dataset.exitProgress=msg
  }
  // A hidden control will refresh from the current snapshot on desktop entry.
  if(!desk.hidden)displayControl(stage,now)
  const playerTotal=totalPlayers(),labels=document.querySelectorAll('.metric:nth-child(6) span')
  updateDisplayText(labels[0],playerTotal)
  if(nativeProfiles)updateDisplayText(labels[1],playerTotal==='—'?'Incomplete':'Confirmed')
  if(!dashboard.hidden)updateOverview(Date.now())
  paintPlots(serverOnly)
}
function displayControl(stage,now){
  const pane=control.querySelector('.stop-progress')
  if(pane.hidden===!!stage)pane.hidden=!stage
  if(stage){
    if(pane.dataset.phase!==sim.shutdown.phase)pane.dataset.phase=sim.shutdown.phase
    updateDisplayText(pane.firstChild,stage.label)
    updateDisplayText(pane.children[1],stage.detail)
    updateDisplayText(pane.lastChild,stage.clock)
  }
  const serverIcon=shortcuts['Server Control']
  if(serverIcon){
    const status=stage?.failed?'attention':sim.pending||stage?'busy':sim.serverError||sim.unknown?'attention':''
    if(serverIcon.dataset.health!==status){
      serverIcon.dataset.health=status
      serverIcon.setAttribute('aria-busy',String(status==='busy'))
      serverIcon.setAttribute('aria-description',status==='attention'?'Server needs attention':status)
    }
  }
  const seconds=(now-sim.started)/1000
  const uptime=(seconds>=86400?Math.floor(seconds/86400)+'d ':'')+duration(seconds%86400)
  const on=sim.online
  const profileLabel=sim.profile+' ['+sim.prefix+']'
  if($('#profile').textContent!==profileLabel)$('#profile').textContent=profileLabel
  updateDisplayText($('#status'),nativeProfiles?serverState(sim):on?'Healthy':sim.id==='hy'&&!sim.downloaded?'Install via Hytale Manager':'Stopped')
  $('#status').dataset.tip=serverStatusError||sim.serverError||''
  $('#status').style.color=stage?.failed?'var(--red)':nativeProfiles&&(sim.pending||stage||serverStatusError)?'var(--cyan)':on?'var(--green)':'var(--red)'
  const locked=nativeProfiles&&serverLocked(sim)
  $('#start').disabled=locked||on||!!window.eccLan&&!lanAllowed(sim,'Start')
  $('#restart').disabled=locked||!on||!!window.eccLan&&!lanAllowed(sim,'Restart')
  $('#serverAuth').hidden=!nativeProfiles||sim.id!=='hy'||!!window.eccLan
  $('#serverAuth').disabled=locked||!on
  $('#stop').disabled=locked||(!on&&!sim.recoveryDue)||!!window.eccLan&&!lanAllowed(sim,'Stop')
  const stopLabel=on||!sim.recoveryDue?'Stop':'Cancel retry'
  const stopButton=$('#stop')
  if(!stopButton.dataset.original)stopButton.dataset.original=stopButton.innerHTML
  if(stopButton.dataset.label!==stopLabel){
    stopButton.dataset.label=stopLabel
    if(stopLabel==='Stop')stopButton.innerHTML=stopButton.dataset.original
    else stopButton.textContent=stopLabel
  }
  $('#automatic').setAttribute('aria-checked',sim.auto==null?'mixed':String(sim.auto))
  const readings=nativeProfiles?[measurement(sim.players,' / '+sim.capacity),sim.started?uptime:'—',sim.pid,measurement(sim.cpu,'%'),measurement(sim.ram,' GiB'),null,sim.nextSave?duration((sim.nextSave-now)/1000):'—',sim.restartWaiting?'Waiting for players':sim.nextRestart?duration((sim.nextRestart-now)/1000):'—']:[sim.players+' / '+sim.capacity,uptime,sim.pid,sim.cpu+'%',sim.ram+' GB',null,duration((sim.save-now)/1000).slice(3),sim.auto?duration((sim.restart-now)/1000):'Off']
  readings.forEach((v,i)=>{if(i!==5)updateDisplayText(values[i],on&&!serverStatusError?v??'—':'—')})
}
const logs=[]
let channel=nativeProfiles?'Program':'Minecraft'
// Only a specific profile can receive native requests. No fallback recipient.
const destinations=new Map([
  ['Discord',{id:'discord:',label:()=> 'Discord · '+discordChannelLabel(discordDestination()),
    online:()=>discordDestination()==='webhook'?!!discordState?.hasWebhook:discordState?.connected??!nativeProfiles}],
  ...profiles.map(serverDestination)
])
function serverDestination(p){
  return [p.name,{p,id:'server:'+p.prefix,label:()=>p.name+' · '+p.profile+(p.setup?'':' ['+p.prefix+']'),online:()=>p.online}]
}
const drafts=new Map()
const composer=$('#composer'),message=$('#message')
const discordPicker=$('#discordChannel'),discordHistory=$('#discordHistory'),discordEmbed=$('#discordEmbed')
const sendMode=$('#sendMode'),delivery=$('#delivery')
const draftKey=t=>t.id+':'+(t.mode||'chat')
const draftSessions=new Map()
const deliverySession=p=>JSON.stringify([p.prefix,p.setup?.revision,p.pid,p.started])
function canDeliver(target){
  const p=target.p
  return destinations.get(p.name)===target&&profiles.includes(p)&&p.online&&!serverLocked(p)&&
    (!window.eccLan||p.lan?.tools?.includes(target.mode==='command'?'commands':'chat'))
}
function sendBlocked(t){
  return nativeProfiles&&(t.sending||(t.p?!canDeliver(t):!t.online?.()))
}
function reportDelivery(text,error=false){
  delivery.textContent=delivery.dataset.tip=text
  delivery.dataset.error=String(error)
}
function updateChat(){
  const discord=channel==='Discord',bot=discord&&discordDestination()!=='webhook'
  composer.classList.toggle('discord',discord)
  discordPicker.hidden=!bot
  discordPicker.disabled=!discordPicker.options.length||!!destinations.get('Discord')?.sending
  discordHistory.hidden=!bot||!discordPicker.options.length
  discordEmbed.hidden=!bot
  discordEmbed.disabled=!discordState?.connected||discordPicker.disabled
  const rows=discord&&message.value.includes('\n')?3:1
  if(message.rows!==rows)message.rows=rows
  $('#discordDelivery').hidden=!nativeProfiles||channel!=='Discord'||!discordState?.hasWebhook
  $('#discordDelivery').disabled=!!destinations.get('Discord')?.sending
  const target=destinations.get(channel)
  if(composer.hidden===Boolean(target))composer.hidden=!target
  if(window.eccLan&&target?.p){
    const allowed=target.p.lan?.tools||[]
    for(const option of sendMode.options)option.disabled=!allowed.includes(option.value==='command'?'commands':'chat')
    composer.hidden=![...sendMode.options].some(option=>!option.disabled)
    if(!composer.hidden&&sendMode.selectedOptions[0]?.disabled){
      target.mode=sendMode.value=[...sendMode.options].find(option=>!option.disabled).value
      message.value=drafts.get(draftKey(target))??''
    }
  }
  const online=!!target && (target.online?.()??!nativeProfiles)
  const auth=$('#serverDevice'),device=online&&target.p&&currentServerDevice(target.p)
  auth.hidden=!device
  auth.textContent=device?'Server Login':''
  auth.onclick=device?()=>serverLogin(target.p):null
  const invalid=nativeProfiles&&(message.value.length>2048||(discord?/[\x00-\x08\x0b-\x1f\x7f]/:/[\x00-\x1f\x7f]/).test(message.value))
  message.disabled=!online||!!target.sending
  $('#send').disabled=!online||invalid||!message.value.trim()||!!sendBlocked(target)
  if(!target)return
  const label=target.label()
  updateDisplayText($('#recipient'),label)
  $('#recipient').dataset.tip=label
  sendMode.hidden=!nativeProfiles||!target.p
  sendMode.disabled=!!target.sending
  composer.classList.toggle('command',target.mode==='command')
  if(nativeProfiles&&!target.p){
    message.placeholder=online?'Message the configured Discord channel…':'Connect in Discord → Bot Settings'
    $('#send').dataset.tip='Send to '+label
    if(message.value.length>2000){$('#send').disabled=true;return reportDelivery('2000 characters max',true)}
    return reportDelivery(target.error||(!online?'Not connected':target.sending?'Sending…':target.sent||'Ready'),!!target.error)
  }
  message.placeholder=!online?'Server offline · draft retained':target.mode==='command'?'Enter a server command…':'Message as Etherium Command Center…'
  if(!nativeProfiles)reportDelivery(online?'Simulated chat':'Offline')
  else if(target.sending)reportDelivery('Sending…')
  else if(invalid)reportDelivery('One line · 2048 characters max',true)
  else if(target.error)reportDelivery(target.error,true)
  else if(!online||serverStatusError)reportDelivery(serverStatusError?'Status unknown':'Offline')
  else if(serverLocked(target.p))reportDelivery('Busy')
  else reportDelivery(target.sent||'Ready')
  $('#send').dataset.tip='Send to '+label
}
sendMode.onchange=()=>{
  const target=destinations.get(channel)
  if(!nativeProfiles||!target?.p||target.sending)return
  target.mode=sendMode.value
  target.error=target.sent=''
  message.value=drafts.get(draftKey(target))??''
  updateChat()
  message.focus()
}
message.oninput=()=>{
  const target=destinations.get(channel)
  if(target){
    drafts.set(draftKey(target),message.value)
    if(nativeProfiles&&target.p)draftSessions.set(draftKey(target),deliverySession(target.p))
    target.error=target.sent=''
  }
  updateChat()
}
message.onpaste=e=>{
  if(channel!=='Discord'&&/[\r\n]/.test(e.clipboardData?.getData('text/plain'))){
    e.preventDefault()
    reportDelivery('Paste one line at a time',true)
  }
}
message.onkeydown=e=>{
  if(e.key!=='Enter'||e.isComposing||channel==='Discord'&&e.shiftKey)return
  e.preventDefault()
  if(!e.repeat&&!e.shiftKey&&!$('#send').disabled)composer.requestSubmit()
}
async function sendToServer(target,text){
  if(target.sending||!canDeliver(target))return
  const {p}=target,mode=target.mode||'chat',key=draftKey(target)
  const label=mode==='command'?'Command':'Chat'
  const session=deliverySession(p),draft=drafts.get(key),started=performance.now()
  const sameTarget=()=>session===deliverySession(p)&&draftKey(target)===key&&canDeliver(target)
  const trace=(level,detail,ms=0)=>window.eccDiagnostic?.(level,'LiveLogs',label+' '+detail,ms)
  const stale='Delivery uncertain. Server changed. Check output before retrying.'
  target.sending=true
  target.error=target.sent=''
  updateChat()
  trace('DEBUG','delivery requested')
  try{
    if(mode==='command'||draftSessions.has(key)&&draftSessions.get(key)!==session){
      const decision=await window.eccPatch.ask({title:'Send '+mode+' to '+target.label()+' ['+p.prefix+']?',tone:'warning',
        message:text,choices:[{value:'cancel',label:'Keep draft'},{value:'send',label:'Send'}]})
      if(decision!=='send'){trace('CONTEXT','review canceled');return}
      if(!sameTarget()||destinations.get(channel)!==target||drafts.get(key)!==draft||message.value.trim()!==text)
        throw Error('Server or draft changed. Review again.')
    }
    trace('CONTEXT','submitted to server adapter')
    const reply=await window.serverRequest('send',p,{mode,text})
    // A delayed send must never roll back newer process observations.
    if(!sameTarget())throw Error(stale)
    const row=reply?.servers?.find(s=>s.prefix===p.prefix)
    if(row&&(!row.online||row.pid!==p.pid||row.started!==p.started))throw Error(stale)
    if(reply?.result?.outcome!=='adapter_returned'||!window.eccLan&&!reply.result.route)
      throw Error('Delivery uncertain. Check server output before retrying.')
    // A successful write acknowledges transport only. Never echo raw command text.
    target.sent='Sent'+(reply.result?.route?' · '+reply.result.route:'')
    if(drafts.get(key)===draft){
      drafts.delete(key)
      draftSessions.delete(key)
      if(destinations.get(channel)===target&&message.value.trim()===text)message.value=''
    }
    record(label+' · '+target.sent,'INFO',p.name)
    if(reply.result?.reply)record(reply.result.reply,'REPLY',p.name)
  }catch(err){
    target.error='Send failed · '+(err.message||'Check server output before retrying.')
    trace('ERROR','delivery failed')
    record(target.error,'ERROR',p.name)
  }finally{
    target.sending=false
    trace('PERF','delivery and review',Math.round(performance.now()-started))
    if(destinations.get(channel)===target){
      updateChat()
      if(document.activeElement===document.body||document.activeElement===$('#send'))message.focus()
    }
    display()
  }
}
composer.onsubmit=e=>{
  e.preventDefault()
  const target=destinations.get(channel)
  const text=message.value.trim()
  if(!target||!text||target.online?.()===false||document.body.classList.contains('collapsed'))return
  if(nativeProfiles){
    const mode=target.mode
    updateChat()
    if(target.mode!==mode||message.value.trim()!==text)return
    if(!$('#send').disabled)return target.p?sendToServer(target,text):sendDiscordChat(target,text)
    return
  }
  // Preview only. Treat even slash-prefixed messages as literal chat.
  record('[ECC] '+text,'CHAT',channel)
  logs.at(-1).row.classList.add('outgoing')
  if(channel==='Discord')window.eccPreviewSent?.(text)
  feed.scrollTop=0
  drafts.delete(draftKey(target))
  message.value=''
  updateChat()
  $('#delivery').textContent='Simulated · sent'
  message.focus()
}
const discordSeen=new Set()
// Reserve the most recent Discord conversation inside the existing bounded
// logs. A verbose game bootstrap can emit thousands of lines between notices.
const discordReserve=100
let discordLogCount=0
function discordChannelLabel(id,compact=false){
  const state=discordState,settings=state?.settings
  const hook=id==='webhook'
  if(hook)id=state?.webhookChannelId
  const index=settings?.channels?.findIndex(c=>c.id===id)??-1
  const name=(state?.channelNames?.[id]||settings?.channels?.[index]?.name||(hook&&settings?.webhookName)||'').trim().replace(/^#+/,'')
  const label=name?'#'+name:hook?'Webhook':!id?'No channel':index>0?'Channel '+(index+1):id===settings?.channelId?'Primary channel':'Channel'
  return label+(id&&!compact?' · '+id:'')
}
function applyDiscordLabels(data){
  if(!discordState?.connected)return
  const previous=discordState
  const changed=previous.messages.map(m=>m.channelId)
  const prefixes=new Map([...new Set(changed)].map(id=>[id,'['+discordChannelLabel(id)+'] ']))
  acceptDiscord({...previous,channelNames:data.channelNames,webhookChannelId:data.webhookChannelId},[])
  for(const [id,old] of prefixes){
    const replacement='['+discordChannelLabel(id)+'] '
    if(old===replacement)continue
    for(const line of queuedRows)if(line.source==='Discord'&&line.text.startsWith(old))line.text=replacement+line.text.slice(old.length)
    for(const line of logs){
      if(line.source!=='Discord')continue
      const cell=line.row.children[3].firstChild
      if(!cell.data.startsWith(old))continue
      updateDisplayText(cell,replacement+cell.data.slice(old.length))
      line.text=line.text.replace(old,()=>replacement)
    }
  }
}
function discordDestination(){
  return $('#discordDelivery').value==='webhook'?'webhook':window.eccDiscord.channelId()
}
let channelChoices='',historyKey='',channelLines
const hiddenDiscordIds=new Set()
function syncChannelPicker(){
  const s=discordState?.settings
  const routes=s?.channels?.length?s.channels:s?.channelId?[{id:s.channelId}]:[]
  const options=routes.map(r=>[r.id,discordChannelLabel(r.id)])
  const hook=$('#discordDelivery').options[1]
  const hookName=discordChannelLabel('webhook',true)
  const hookLabel=hookName==='Webhook'?'Webhook':hookName+' · Webhook'
  if(hook.textContent!==hookLabel)hook.textContent=hookLabel
  const stamp=JSON.stringify(options)
  if(stamp!==channelChoices){
    channelChoices=stamp
    discordPicker.replaceChildren(...options.map(([id,name])=>new Option(name,id)))
    for(const key of drafts.keys()){
      if(key.startsWith('discord:')&&key!=='discord:webhook:chat'&&!routes.some(r=>key==='discord:'+r.id+':chat'))drafts.delete(key)
    }
  }
  const destination=window.eccDiscord.channelId()
  if(discordPicker.value!==destination)discordPicker.value=destination
  const label=discordChannelLabel(discordPicker.value)
  const delivery=$('#discordDelivery')
  const botLabel=discordPicker.value?discordChannelLabel(discordPicker.value,true)+' · Bot':'Bot channel'
  if(delivery.options[0].textContent!==botLabel)delivery.options[0].textContent=botLabel
  const hint=delivery.value==='webhook'?discordChannelLabel('webhook'):label
  if(delivery.dataset.tip!==hint)delivery.dataset.tip=hint
  if(discordPicker.dataset.tip!==label)discordPicker.dataset.tip=label
}
function filteredDiscord(){
  return channel==='Discord'&&discordPicker.value&&discordDestination()!=='webhook'&&discordHistory.getAttribute('aria-pressed')==='true'
}
function channelMessages(){
  return (discordState?.messages||[]).filter(m=>m.channelId===discordPicker.value&&!hiddenDiscordIds.has(m.id)).slice(-100)
}
function renderDiscordHistory(){
  const selected=!!filteredDiscord()
  const label=selected?'Show all Discord channels':'Show selected channel history'
  if(discordHistory.dataset.tip!==label){
    discordHistory.setAttribute('aria-label',label)
    discordHistory.dataset.tip=label
    discordHistory.textContent=selected?'Show all':'History'
  }
  if(!selected){
    if(channelLines&&feed.firstElementChild===channelLines)feed.replaceChildren(logLines)
    return
  }
  const items=channelMessages()
  const destinationName=discordChannelLabel(discordPicker.value,true)
  const stamp=discordPicker.value+':'+destinationName+':'+items.map(m=>m.id).join(',')
  let arrivals=0,anchor
  if(historyKey!==stamp){
    const start=performance.now()
    const prior=new Map([...channelLines?.querySelectorAll('[data-discord-id]')||[]].map(row=>[row.dataset.discordId,row]))
    if(reviewingLogs&&feed.firstElementChild===channelLines&&historyKey.startsWith(discordPicker.value+':')){
      arrivals=items.reduce((sum,item)=>sum+Number(!prior.has(item.id)),0)
      const top=feed.getBoundingClientRect().top
      for(const row of prior.values()){
        const rect=row.getBoundingClientRect()
        if(rect.bottom>top&&items.some(item=>item.id===row.dataset.discordId)){anchor={row,y:rect.top};break}
      }
    }
    const next=newLogLines()
    const fragment=document.createDocumentFragment()
    const rows=items.map(m=>{
      if(prior.has(m.id))return prior.get(m.id)
      const row=window.eccDiscord.renderMessage(fragment,m)
      row.dataset.discordId=m.id
      return row
    })
    appendVisible(rows,next)
    if(!rows.length)next.textContent='No recent messages in this channel.'
    const heading=document.createElement('strong')
    heading.className='edc-name'
    heading.textContent=destinationName
    next.prepend(heading)
    channelLines=next
    historyKey=stamp
    window.eccDiagnostic?.('PERF','LiveLogs','Rendered selected Discord channel history.',performance.now()-start)
  }
  if(feed.firstElementChild!==channelLines){
    feed.replaceChildren(channelLines)
    if(anchor)feed.scrollTop+=anchor.row.getBoundingClientRect().top-anchor.y
    if(arrivals)logArrival(arrivals)
    else if(!reviewingLogs)followLatest()
  }
}
discordPicker.onchange=()=>{
  discordHistory.setAttribute('aria-pressed','true')
  window.eccDiscord.selectChannel(discordPicker.value)
  followLatest()
}
discordHistory.onclick=()=>{
  discordHistory.setAttribute('aria-pressed',String(!filteredDiscord()))
  renderDiscordHistory()
  followLatest()
}
discordEmbed.onclick=()=>window.eccDiscord.composeEmbed(message)
window.openDiscordLogs=()=>{
  if(document.body.classList.contains('collapsed'))$('#collapse').click()
  showLogs('Discord')
  if(!message.disabled)message.focus()
  else $('#channels .selected')?.focus()
}
$('#discordDelivery').onchange=selectDiscordTarget
function selectDiscordTarget(){
  syncChannelPicker()
  const target=destinations.get('Discord')
  if(!discordState?.hasWebhook)$('#discordDelivery').value='bot'
  const next='discord:'+discordDestination()
  if(target.id!==next){
    target.id=next
    target.sent=target.error=''
    if(channel==='Discord')message.value=drafts.get(draftKey(target))??''
  }
  if(channel==='Discord'){updateChat();renderDiscordHistory()}
}
window.addEventListener('ecc-discord-channel',selectDiscordTarget)
function acceptDiscord(data,incoming=data.messages,delta=false){
  // A message-only delta keeps the route, channel names and credentials.
  // Avoid rebuilding the composer while the operator is typing or resizing.
  const messagesOnly=delta&&discordState?.connected===data.connected&&discordState?.status===data.status
  discordState=data
  window.eccDiscord.update(data)
  if(!messagesOnly)selectDiscordTarget()
  else if(filteredDiscord())renderDiscordHistory()
  for(const m of incoming){
    if(discordSeen.has(m.id))continue
    discordSeen.add(m.id)
    if(discordSeen.size>1600)discordSeen.delete(discordSeen.values().next().value)
    const time=new Date(m.time)
    const summary=m.embed?' · '+(m.embed.title||m.embed.description||'Embed'):''
    queuedRows.push({source:'Discord',text:'['+discordChannelLabel(m.channelId)+'] <'+m.author+'> '+m.text+summary,level:m.bot?'REPLY':'CHAT',
      time:time.toLocaleDateString('sv-SE')+' '+time.toTimeString().slice(0,8)})
  }
  schedulePendingLogs()
}
if(window.eccLan)window.eccLan.acceptDiscord=data=>acceptDiscord(data)
async function sendDiscordChat(target,text){
  const key=draftKey(target)
  target.sending=true;target.error=target.sent='';updateChat()
  try{
    if(window.eccLan)await window.eccLan.discordSend(discordDestination(),text)
    else await window.discordRequest('Send',{text,channelId:discordDestination()})
    drafts.delete(key)
    if(channel==='Discord'&&key===draftKey(target))message.value=''
    if(key===draftKey(target))target.sent='Sent · Discord'
  }catch(e){if(key===draftKey(target))target.error=e.message}
  finally{target.sending=false;updateChat()}
}
function record(message,level='INFO',source=sim.name,ago=0){
  if(level==='ERROR'&&source==='Program'&&!ago)window.eccFailureNotice?.()
  const date=new Date(Date.now()-ago*1000)
  const time=date.toLocaleDateString('sv-SE')+' '+date.toTimeString().slice(0,8)
  appendEntry(message,level,source,time)
  filterLogs()
}
// Keep older lines searchable and selectable. The browser can skip layout of
// whole offscreen groups while the log drawer or desktop changes size.
const parkedLogs=new Map()
let logSerial=0
function newLogLines(){
  const lines=document.createElement('div')
  lines.className='log-lines'
  return lines
}
let logLines=newLogLines(),feedHeight=0
// Read the settled viewport outside the click handler, never force layout here.
new ResizeObserver(([entry])=>{feedHeight=entry.contentRect.height}).observe(feed)
feed.setAttribute('aria-label',channel+' live logs')
feed.append(logLines)
let reviewingLogs=false,unreadLogs=0
const latestLog=$('#latestLog')
function followLatest(){
  reviewingLogs=false
  unreadLogs=0
  latestLog.hidden=true
  feed.scrollTop=0
}
latestLog.onclick=followLatest
feed.addEventListener('scroll',()=>{
  reviewingLogs=feed.scrollTop < -3
  if(!reviewingLogs)unreadLogs=0
  latestLog.hidden=!reviewingLogs
  if(!unreadLogs)latestLog.textContent='↓ Jump to latest'
},{passive:true})
function logArrival(count){
  // The reversed viewport keeps zero pinned without forcing synchronous layout.
  if(!reviewingLogs)return
  unreadLogs+=count
  latestLog.textContent='↓ Jump to latest · '+unreadLogs+' new'
}
function appendVisible(rows,container=logLines){
  let group=container.lastElementChild
  let index=0
  if(group&&group.childElementCount<12){
    index=Math.min(rows.length,12-group.childElementCount)
    if(index)group.append(...rows.slice(0,index))
  }
  // Fill each new block offscreen before attaching it to the live feed.
  for(;index<rows.length;index+=12){
    group=document.createElement('div')
    group.className='log-block'
    group.append(...rows.slice(index,index+12))
    container.append(group)
  }
  if(container===logLines&&feed.firstElementChild===container)logArrival(rows.length)
}
function appendEntry(message,level,source,time,pending,prefix,lanId){
  // Reuse only an expired, detached row. Keep the same selectable text and
  // severity layout without allocating five elements for every burst line.
  let row
  if(logs.length>=500){
    let index=0
    if(discordLogCount<discordReserve||discordLogCount===discordReserve&&source!=='Discord'){
      while(logs[index].source==='Discord')index++
    }else if(source==='Discord'&&discordLogCount>=discordReserve){
      index=logs.findIndex(item=>item.source==='Discord')
    }
    const expired=index>0?logs.splice(index,1)[0]:logs.shift(),old=expired.row,group=old.parentElement
    if(expired.source==='Discord')discordLogCount--
    old.remove()
    if(group?.classList.contains('log-block')&&!group.childElementCount)group.remove()
    if(!parkedLogs.get(expired.source)?.childElementCount)parkedLogs.delete(expired.source)
    row=old
  }else{
    row=document.createElement('div')
    for(const tag of ['time','b','em','span']){
      const cell=document.createElement(tag)
      cell.append(document.createTextNode(''))
      row.append(cell)
    }
  }
  const severity='entry '+level.toLowerCase()
  if(row.className!==severity)row.className=severity
  const cells=row.children
  updateDisplayText(cells[0].firstChild,'['+time+']')
  updateDisplayText(cells[1].firstChild,level)
  updateDisplayText(cells[2].firstChild,source)
  updateDisplayText(cells[3].firstChild,message)
  // Only Program errors with a host request identity can open matching evidence.
  // Rows are recycled under load, so clear old actions on every reuse.
  const text=cells[3]
  const request=source==='Program'&&level==='ERROR'&&window.eccOpenRequestJournal&&
    (!window.eccLan||window.eccLan.readJournal)&&
    /^(.{1,128}? · request \d{1,10}) · /.exec(message)?.[1]
  if(request){
    text.dataset.journalRequest=request
    text.setAttribute('role','button')
    text.setAttribute('aria-label','Open Journal for '+request+'. '+message)
    text.tabIndex=0
  }else if(text.hasAttribute('data-journal-request')){
    for(const attr of ['data-journal-request','role','aria-label','tabindex'])text.removeAttribute(attr)
  }
  logs.push({source,prefix,row,level,message,time,lanId,serial:++logSerial,text:[time,level,source,message].join(' ')})
  if(source==='Discord')discordLogCount++
  if(channel===source||channel==='All'){
    if(pending)pending.push(row)
    else appendVisible([row])
  }else if(parkedLogs.has(source))appendVisible([row],parkedLogs.get(source))
}
// A single pair of handlers avoids creating closures for high-volume log lines.
function openRequestEvidence(event){
  const request=event.target?.dataset?.journalRequest
  if(!request)return
  if(event.type==='keydown'){
    if(event.repeat||!['Enter',' '].includes(event.key))return
    event.preventDefault()
  }else if(!window.getSelection()?.isCollapsed)return
  window.eccOpenRequestJournal?.(request)
}
feed.addEventListener('click',openRequestEvidence)
feed.addEventListener('keydown',openRequestEvidence)
// Queue plain text, rendering at most one bounded batch per frame. Keep the
// log arrival time even when painting a backlog after restoring the window.
let queuedRows=[],renderQueued=false,burstSize=0,paintTime=0,worstFrame=0,queuedAt=0,dropped=0
let peakLogDom=0,peakLogFilter=0,peakLogWork=0,logFrameLimit=48
function appendServerLogs(batch){
  if(!nativeProfiles||!Array.isArray(batch)||!batch.length)return
  const sources=new Map(profiles.map(p=>[p.prefix,p.name]))
  const date=new Date()
  const time=date.toLocaleDateString('sv-SE')+' '+date.toTimeString().slice(0,8)
  for(const item of batch){
    if(typeof item?.text!=='string')continue
    const source=item.prefix?sources.get(item.prefix):item.botJournal===true?'Discord':'Program'
    if(!source)continue
    const level=typeof item.level==='string'&&/^[A-Z]{2,8}$/.test(item.level)?item.level:'INFO'
    if(item.prefix)globalThis.eccLanOutput?.(item.prefix,level,item.text)
    queuedRows.push({text:item.text,level,source,prefix:item.prefix,time:item.diagnosticTime||time})
  }
  schedulePendingLogs()
}
function schedulePendingLogs(){
  if(queuedRows.length>1000){
    const overflow=queuedRows.length-1000
    let reserved=0
    for(let i=queuedRows.length-1;i>=0&&reserved<discordReserve;i--){
      if(queuedRows[i].source==='Discord')reserved++
    }
    // Keep the latest Discord rows and fill the rest in original order.
    let write=queuedRows.length,slots=1000
    for(let i=queuedRows.length-1;i>=0&&slots;i--){
      const item=queuedRows[i]
      if(item.source==='Discord'&&reserved)reserved--
      else if(slots<=reserved)continue
      queuedRows[--write]=item
      slots--
    }
    queuedRows.splice(0,overflow)
    dropped+=overflow
  }
  if(!renderQueued&&queuedRows.length)scheduleLogs()
}
function scheduleLogs(){
  renderQueued=true
  queuedAt=performance.now()
  requestAnimationFrame(renderLogFrame)
}
function renderLogFrame(){
  const start=performance.now()
  worstFrame=Math.max(worstFrame,start-queuedAt)
  const visible=[]
  // Up to four blocks per frame, bounded by the time check below.
  const limit=Math.min(queuedRows.length,logFrameLimit)
  let count=0
  while(count<limit){
    const {text,level,source,time,prefix,lanId}=queuedRows[count++]
    appendEntry(text,level,source,time,visible,prefix,lanId)
    if(performance.now()-start>=3)break
  }
  queuedRows.splice(0,count)
  burstSize+=count
  const domStart=performance.now()
  if(visible.length)appendVisible(visible)
  const filterStart=performance.now()
  if(!queuedRows.length)filterLogs()
  const end=performance.now(),work=end-start
  peakLogDom=Math.max(peakLogDom,filterStart-domStart)
  peakLogFilter=Math.max(peakLogFilter,end-filterStart)
  peakLogWork=Math.max(peakLogWork,work)
  logFrameLimit=work>5?Math.max(6,Math.floor(logFrameLimit/2)):Math.min(48,logFrameLimit+2)
  paintTime+=work
  if(queuedRows.length)return scheduleLogs()
  renderQueued=false
  if(dropped)window.eccDiagnostic?.('WARN','LiveLogs','Queued rows dropped '+dropped,0)
  if(burstSize>=100||worstFrame>=50||paintTime>=16)
    window.eccDiagnostic?.('PERF','LiveLogs','Rendered '+burstSize+' rows. Peak wait '+Math.round(worstFrame)+' ms, work '+peakLogWork.toFixed(1)+' ms, DOM append '+peakLogDom.toFixed(1)+' ms, filter '+peakLogFilter.toFixed(1)+' ms',Math.round(paintTime))
  peakLogDom=peakLogFilter=peakLogWork=0
  burstSize=paintTime=worstFrame=dropped=0
}
function showLogs(key){
  if(key==='Discord'&&window.eccLan?.state?.role==='Owner')window.eccLan.refreshDiscord?.()
  if(!logTabs.has(key))key='Program'
  const previous=channel
  if(nativeProfiles&&channel!==key){
    const destination=destinations.get(key)?.p?'server':key==='Discord'?'Discord':key==='Program'?'Program':'All'
    window.eccDiagnostic?.('CONTEXT','LiveLogs','Switched channel to '+destination,0)
  }
  channel=key
  const target=destinations.get(key)
  const mode=target?.mode||'chat',draft=target?drafts.get(draftKey(target))??'':''
  if(sendMode.value!==mode)sendMode.value=mode
  if(message.value!==draft)message.value=draft
  updateChat()
  // Keep the existing grouped nodes across desktop switches. All shares the
  // very same rows in chronological order, so it invalidates source groups.
  if(previous!==key){
    feed.setAttribute('aria-label',key+' live logs')
    if(previous!=='All'&&key!=='All'&&logLines.childElementCount)parkedLogs.set(previous,logLines)
    if(key==='All')parkedLogs.clear()
    const restored=parkedLogs.get(key)
    logLines=restored||newLogLines()
    if(restored)parkedLogs.delete(key)
    else appendVisible(logs.filter(l=>key==='All'||l.source===key).map(l=>l.row))
    // Always paint the newest group immediately, even during a desktop switch.
    // Size the first batch for the drawer and restore the rest in order.
    // The marker belongs to this history only. A rapid switch, eviction or
    // Clear can move or remove its rows without a stale callback reviving them.
    // Until the first measurement, use the maximum expanded drawer height.
    const lineHeight=document.body.classList.contains('compact')?15:19
    const keep=Math.max(1,Math.ceil((feedHeight||innerHeight/2)/(12*lineHeight)))
    if(logLines.childElementCount>keep&&logLines.firstChild.nodeType===1){
      const older=document.createDocumentFragment(),marker=document.createComment('Earlier log groups')
      older.append(...Array.from(logLines.children).slice(0,-keep))
      logLines.prepend(marker)
      requestAnimationFrame(()=>{
        // Split long histories over two frames, nearest rows first. The marker
        // stays before both batches so clearing the feed cancels either one.
        if(older.childElementCount<=12)return marker.replaceWith(older)
        marker.after(...Array.from(older.children).slice(-12))
        requestAnimationFrame(()=>marker.replaceWith(older))
      })
    }
    feed.replaceChildren(logLines)
  }
  if(key==='Discord')renderDiscordHistory()
  const selected=logTabs.get(key)
  if(previous!==key)logTabs.get(previous)?.classList.remove('selected')
  selected?.classList.add('selected')
  // The reversed feed follows the latest line at its natural origin. Writing
  // scrollTop even when already there forces layout of the entire new desktop.
  if(reviewingLogs)followLatest()
  if(selected)revealSelection.observe(selected)
}
const logTabs=new Map()
function addLogTab(key,glyph){
  logTabs.set(key,button($('#channels'),key,glyph,()=>showLogs(key)))
}
// A saved profile is not a live source. Keep history in All and drafts keyed
// by recipient, even after a feed disappears. Never redirect chat to another game.
function syncServerTabs(){
  let follow=false
  for(const p of profiles){
    const tab=logTabs.get(p.name)
    if(p.online&&p.logAvailable!==false&&!p.unknown&&!serverStatusError&&!serverLost){
      if(!tab){
        addLogTab(p.name,p.id)
        if(p===sim&&!desk.hidden&&channel==='Program')follow=true
      }
    }else if(tab){
      tab.remove()
      logTabs.delete(p.name)
    }
  }
  if(!logTabs.has(channel))showLogs('Program')
  else if(follow)showLogs(sim.name)
}
for(const [key,glyph] of Object.entries({All:'Profiles',Program:'terminal',Discord:'Discord'}))addLogTab(key,glyph)
syncServerTabs()
if(!nativeProfiles){
record('Desktop preview started with simulated profiles.','INFO','Program',262)
record('Profile cache ready.','DEBUG','Program',261)
record('Telemetry refresh completed in 4 ms.','PERF','Program',260)
record('Scheduled world save queued.','QUEUE','Program',259)
record('Connected to #server-chat','INFO','Discord',260)
record('<MinerFox> Is Survival online?','CHAT','Discord',95)
record('[ECC Bot] Survival is online with 8 players.','CHAT','Discord',93)
record('World saved.','INFO','Valheim',248)
record('4 survivors online.','INFO','Project Zomboid',240)
for(const p of profiles.slice(3))record(p.online?p.profile+' online · '+p.players+' players connected':'Server files not installed. Open Hytale Manager.','INFO',p.name,225)
record('Server started on port 25565 (PID 48216)','INFO','Minecraft',223)
record('Done (12.048s)! For help, type "help"','INFO','Minecraft',211)
record('Player MinerFox joined the game (7/20)','INFO','Minecraft',119)
record('<MinerFox> Meet at the lakeside base?','CHAT','Minecraft',95)
record('Player Survivor94 joined the game (8/20)','INFO','Minecraft',78)
record('<Survivor94> On my way with the diamonds!','CHAT','Minecraft',56)
record('World saved in 2.41 s','INFO','Minecraft',38)
}
showLogs(channel)
$('#copy').onclick=async()=>{
  try{await navigator.clipboard.writeText(filteredDiscord()?channelLines.innerText:logs.filter(l=>channel==='All'||l.source===channel).map(l=>l.text).join('\n'));$('#feedback').textContent='Logs copied'}
  catch{const range=document.createRange();range.selectNodeContents(feed);getSelection().removeAllRanges();getSelection().addRange(range);$('#feedback').textContent='Press Ctrl+C to copy'}
}
$('#clear').onclick=()=>{
  if(channel==='Discord'||channel==='All'){
    for(const m of filteredDiscord()?channelMessages():discordState?.messages||[])hiddenDiscordIds.add(m.id)
    while(hiddenDiscordIds.size>1600)hiddenDiscordIds.delete(hiddenDiscordIds.values().next().value)
    if(filteredDiscord()){renderDiscordHistory();return}
  }
  queuedRows=channel==='All'?[]:queuedRows.filter(l=>l.source!==channel)
  for(let i=logs.length-1;i>=0;i--)if(channel==='All'||logs[i].source===channel)logs.splice(i,1)
  if(channel==='All'||channel==='Discord')discordLogCount=0
  logLines.replaceChildren()
  showLogs(channel)
  filterLogs()
}
function measurement(value,suffix){
  return Number.isFinite(value)?Number(value.toFixed(2))+suffix:'—'
}
function totalPlayers(){
  if(nativeProfiles)return headerPlayerSummary(profiles,serverStatusError,Date.now()).total
  if(serverStatusError||profiles.some(p=>p.online&&!Number.isFinite(p.players)))return '—'
  return profiles.reduce((sum,p)=>sum+(p.online?p.players:0),0)
}
function serverState(p){
  if(p.shutdown&&!serverStatusError&&!p.unknown)return shutdownStage(p).label
  if(p.pending)return p.pending
  if(serverStatusError||p.unknown)return 'Unknown'
  if(!p.checked)return 'Checking…'
  if(window.eccLan&&p.lan?.status&&!['Offline','Online'].includes(p.lan.status))return p.lan.status
  if(!p.online)return p.recoveryDue?'Retry · '+duration((p.recoveryDue-Date.now())/1000):'Stopped'
  if(p.id==='hy'&&p.login&&!p.login.joinable){
    if(p.login.state==='Pending')return 'Awaiting approval'
    if(['Expired','Cancelled','Failed'].includes(p.login.state))return 'Login required'
    return 'Starting · Verifying login'
  }
  if(p.idleDue)return 'Idle · '+duration(Math.max(0,(p.idleDue-Date.now())/1000))
  const count=confirmedPlayerCount(p,Date.now())
  return count===0?'Online · Idle':count>0?'Online · Active':'Running'
}
function serverLocked(p){
  if(window.eccLan&&!headerStatusFresh(p,serverStatusError,Date.now()))return true
  return !!p.unknown||!!p.pending||!!p.shutdown||!p.checked||!!serverStatusError||!!p.editor?.saving
}
// Only the trusted desktop WebView receives this channel. A remote client
// gets a narrow snapshot and one-use process/profile references, never IPC.
function attachLanControls(host){
  const requests=new Map(),versions=new WeakMap(),events=[]
  // Aggregate at ingestion, independent of log visibility or rendering backlog.
  // Never retain text, diagnostic timestamps, player identities or commands here.
  const buckets=new Map()
  let eventSerial=0
  function publish(source,text,level){
    const entry={id:'game-'+(++eventSerial),stamp:Date.now(),time:new Date().toLocaleTimeString(),source,text,level}
    events.push(entry)
    if(events.length>120)events.shift()
    return entry
  }
  // Program diagnostics and Discord conversations stay on the host. Only
  // count newly rendered entries, including ones outside the selected tab.
  const activity=new Map()
  let lastSerial=0
  function lanLogs(){
    const slot=Math.floor(Date.now()/10000)
    for(let i=logs.length-1;i>=0&&logs[i].serial>lastSerial;i--){
      const {source,level}=logs[i]
      if(source!=='Program'&&source!=='Discord')continue
      let entry=activity.get(source)
      if(entry?.slot!==slot){
        entry={system:true,source,slot,total:0,warnings:0,errors:0}
        activity.set(source,entry)
        events.push(entry)
        if(events.length>120)events.shift()
      }
      entry.total++
      if(level==='WARN')entry.warnings++
      if(level==='ERROR')entry.errors++
    }
    if(logs.length)lastSerial=Math.max(lastSerial,logs.at(-1).serial)
    return events
  }
  // Only publish fixed descriptions and numeric counts. Even ordinary game
  // output can contain credentials, player addresses and private chat.
  const consoleEvents=[
    [/\bjoined the game\b/i,'A player joined the game.'],
    [/\bleft the game\b/i,'A player left the game.'],
    [/\bDone \([\d.]+s\)!/i,'Server initialization completed.'],
    [/\b(?:saving (?:players|worlds|chunks)|save-all)\b/i,'Saving game data.'],
    [/\b(?:saved the game|all dimensions are saved|all chunks are saved)\b/i,'Game data saved.'],
    [/\bbackup (?:completed|finished|successful)\b/i,'Backup completed.'],
    [/\b(?:stopping server|shutdown requested)\b/i,'Server shutdown in progress.'],
    [/\b(?:failed to bind|address already in use)\b/i,'The server could not bind its port.'],
    [/\b(?:outofmemoryerror|out of memory)\b/i,'The server reported insufficient memory.'],
    [/\b(?:authentication required|no server tokens configured)\b/i,'Authentication required on the host.']
  ]
  globalThis.eccLanOutput=(prefix,level,line)=>{
    const slot=Math.floor(Date.now()/10000)
    let b=buckets.get(prefix)
    if(b?.slot!==slot){
      b={slot,total:0,warnings:0,errors:0,entry:publish(prefix,'','INFO')}
      buckets.set(prefix,b)
    }
    b.total++
    if(level==='WARN')b.warnings++
    if(level==='ERROR')b.errors++
    b.entry.level=b.errors?'ERROR':b.warnings?'WARN':'INFO'
    b.entry.text='Server output · Lines '+b.total+' · Warnings '+b.warnings+' · Errors '+b.errors
    if(typeof line!=='string'||b.details>=20)return
    const sample=line.slice(-512)
    const count=sample.match(/(?:there are |default \()(\d{1,5})(?: of a max of \d+ players online|\):)/i)
    const detail=count?'Players reported online · '+count[1]:consoleEvents.find(([pattern])=>pattern.test(sample))?.[1]
    if(detail&&detail!==b.last){
      b.details=(b.details||0)+1
      b.last=detail
      publish(prefix,detail,['ERROR','WARN'].includes(level)?level:'INFO')
    }
  }
  const states=['Server process running.','Game exited. Launcher open.','Server offline.','Joinable confirmed.']
  globalThis.eccLanState=(prefix,state)=>{
    if(states.includes(state))publish(prefix,state,'INFO')
  }
  window.eccLanRequest=(op,ip='',extra={})=>new Promise((resolve,reject)=>{
    const id=crypto.randomUUID()
    const timer=setTimeout(()=>{requests.delete(id);reject(Error('Refresh Browser access to confirm its current state.'))},15000)
    requests.set(id,{resolve,reject,timer})
    host.postMessage({...extra,type:'lan.settings',id,op,ip})
  })
  function event(p,text,level='INFO',localText=text){
    publish(p.prefix,text,level)
    logServer(p,'LAN browser · '+localText,level)
  }
  function version(p){
    const key=JSON.stringify([p.setup?.revision,p.pid,p.started,p.gameIdentity,p.online,p.players])
    if(versions.get(p)?.key!==key)versions.set(p,{key,id:crypto.randomUUID().replaceAll('-','')})
    return versions.get(p).id
  }
  function fresh(p){
    return !serverLost&&headerStatusFresh(p,serverStatusError,Date.now())&&!p.unknown
  }
  function snapshot(p){
    const ok=fresh(p),available=ok&&!serverBatch&&!!p.setup?.revision
    const history=[]
    if(ok&&p.online){
      const [cpu,ram]=p===sim?series.slice(6):p.history||[[],[]]
      for(let i=Math.max(0,cpu.length-60);i<cpu.length;i++){
        const sample=cpu[i],memory=ram[i]
        if(!Number.isFinite(sample?.time)||sample.time<p.started)continue
        history.push([sample.time,Number.isFinite(sample.value)?sample.value:null,
          memory?.time===sample.time&&Number.isFinite(memory.value)?memory.value:null])
      }
    }
    return {prefix:p.prefix,name:p.profile,game:p.name,gameId:p.id,revision:version(p),outcome:p.lanOutcome,
      configRevision:/^[a-f0-9]{64}$/i.test(p.setup?.revision)?p.setup.revision:undefined,
      history,online:ok&&p.online,players:ok&&p.online?confirmedPlayerCount(p,Date.now()):null,
      // Preserve the freshness window with the count. Without these fields the
      // header deliberately treats every native roster as unconfirmed, even
      // though idle policy already received and accepted the same /who reply.
      started:ok&&p.online?p.started:null,playersObserved:ok&&p.online?p.playersObserved:null,
      playersUntil:ok&&p.online?p.playersUntil:null,capacity:p.capacity,
      cpu:ok?p.cpu:null,ram:ok?p.ram:null,uptime:ok&&p.started?duration((Date.now()-p.started)/1000):'—',
      status:p.pending?'Working':!ok?'Unknown':p.launcherPending?'Launcher open':p.shutdown?'Stopping':p.online?'Online':'Offline',
      canStart:available&&!serverExclusion('Start',p),canStop:available&&!serverExclusion('Stop',p),canRestart:available&&!serverExclusion('Restart',p)}
  }
  function dispatch(data){
    if(data.expires<Date.now())return {ok:false,error:'Request expired. Refresh before retrying.'}
    if(data.action==='exit-review'){
      if(typeof window.eccExit!=='function'||document.querySelector('dialog[open]'))return {ok:false}
      window.eccExit(false)
      return {ok:true}
    }
    if(data.action==='status')return {ok:true,servers:profiles.map(snapshot),uptimeSec:Math.floor((Date.now()-origin)/1000),metrics:window.eccPerformance.hostSummary(),
      logs:lanLogs(),operations:window.eccOperations?.browserSnapshot?.()}
    const action=new Map([['start','Start'],['stop','Stop'],['restart','Restart']]).get(data.action)
    const p=profiles.find(item=>item.prefix===data.prefix)
    if(!action||!p||version(p)!==data.revision||!snapshot(p)['can'+action]||document.querySelector('dialog[open]')){
      return {ok:false,error:'Server unavailable, changed or awaiting local confirmation. Refresh and check ECC.'}
    }
    versions.delete(p)
    event(p,action+' requested from LAN browser.','QUEUE',action+' requested by '+data.peer)
    runServers(action,[{p,pid:p.pid,started:p.started,gameIdentity:p.gameIdentity,revision:p.setup.revision,lanTicket:data.id}]).then(counts=>{
      const state=counts.completed?'completed':counts.cancelled?'cancelled':counts.skipped?'skipped':'unconfirmed'
      p.lanOutcome={device:data.device,action:data.action,revision:data.revision,state}
      if(counts.completed)event(p,action+' completed.')
      else if(counts.cancelled||counts.skipped)event(p,action+' '+state+' before dispatch. No command was sent.','WARN')
      else event(p,action+' unconfirmed. Check server status before retrying.','WARN')
    }).catch(()=>{
      p.lanOutcome={device:data.device,action:data.action,revision:data.revision,state:'unconfirmed'}
      event(p,action+' unconfirmed. Review Operations on the server PC before retrying.','ERROR')
    })
    return {ok:true,message:action+' queued. Check the server status for completion.'}
  }
  async function gameTask(op,prefix,args={}){
    const p=profiles.find(item=>item.prefix===prefix)
    const reject=()=>{throw Error('Game action unavailable. Refresh the server and check desktop output before retrying.')}
    if(!p?.setup?.revision||!args||typeof args!=='object'||Array.isArray(args))reject()
    const id=version(p),tools=Object.keys(gameTools(p.id))
    const tabs=['Commands',...tools.map(name=>commandApps[name]).filter(x=>x&&x!=='Checks')]
    const route=p.setup.protocol==='HTTPS API'?'API':p.setup.protocol
    const protocols=['PID','STDIN',...['RCON','Telnet','API','REST'].filter(v=>v===route)]
    const active=()=>fresh(p)&&!!p.online&&!serverBatch&&!serverLocked(p)
    const inspect=['pz','hy','spt','vh','sf'].includes(p.id)
    if(op==='overview')return {version:id,online:active(),tools,protocols,tabs,inspect,enabled:route!=='Disabled'}
    const valid=()=>profiles.includes(p)&&args.version===id&&version(p)===id
    if(!valid())reject()
    const line=(x,max)=>typeof x==='string'&&x.length<=max&&!/[\p{Cc}\u2028\u2029]/u.test(x)
    const safe=x=>line(x,512)&&!/(?:[a-z]:[\\/]|\\\\|https?:\/\/|password|secret|token|api.?key|\/auth\b)/i.test(x)
    async function request(task,live=true){
      if(!valid()||live&&!active())reject()
      let reply
      try{reply=await task()}catch{reject()}
      if(!reply?.result||!valid()||live&&!active())reject()
      return reply.result
    }
    if(op==='verify'){
      const report=await window.profileMaintenance(p,'verify','offline')
      if(!valid())reject()
      const severity=['ready','blocked','mismatch','pending','optional','untested'].includes(report.severity)?report.severity:'untested'
      return {severity,facts:[report.status==='checked'?'Profile checked':'Review profile settings',
        ...(report.findings||[]).slice(0,50).map(f=>safe(f.message)?f.message:'Review this finding in the desktop Verify panel.')]}
    }
    if(op==='fika'&&p.id==='spt'&&args.confirmed===true&&['Start','Stop'].includes(args.action)){
      const r=await request(()=>window.serverRequest('fika',p,{op:args.action}))
      return {facts:['Fika manager processes · '+(Array.isArray(r.pids)?r.pids.length:'Unknown')]}
    }
    if(op==='hytale'&&p.id==='hy'&&fresh(p)&&!p.online&&!serverLocked(p)&&
      ['Files','DownloaderCheck','DownloaderVersion','ServerCheck','CheckMods'].includes(args.action)){
      // CheckMods saves linked-project metadata, including from Game Tools.
      const checking=args.action==='CheckMods'
      if(checking){
        if(args.confirmed!==true||modTarget(prefix)!==p||!modStopped(p)||modBusy.has(p))reject()
        modViews.delete(p)
        modBusy.add(p)
      }
      let r
      try{r=await request(()=>window.toolRequest('game',p,{operation:'Hytale',op:args.action}),false)}
      finally{if(checking)modBusy.delete(p)}
      if(checking&&(modTarget(prefix)!==p||r.profileRevision&&r.profileRevision!==p.setup.revision))reject()
      const facts=[safe(r.message)?r.message:'Check completed. Review the result on the host.']
      if(args.action==='CheckMods')for(const file of (r.files||[]).slice(0,80)){
        if(file.kind==='mod'&&safe(file.name))facts.push(file.name+(file.current?' · Current':' · Review version'))
      }
      return {facts}
    }
    if(op==='catalog'){
      const {tab,search='',offset=0}=args
      if(!tabs.includes(tab)||!line(search,96)||!Number.isSafeInteger(offset)||offset<0||offset>600000||offset%60)reject()
      const r=await request(()=>window.toolRequest('catalog',p,{tab,search,offset,...(tab==='Modded'?{modKind:'Item'}:{})}),false)
      let budget=512*1024
      return {total:Number(r.total)||0,entries:r.entries.slice(0,60).filter(x=>safe(x.label)&&safe(x.command))
        .map(({label,command,id,kind,thumbnail})=>{
          const item={label,command,id:safe(id)?id:'',kind:kind==='Vehicle'?'Vehicle':'Item'}
          if(typeof thumbnail==='string'&&thumbnail.length<=Math.min(budget,65536)&&
            /^data:image\/png;base64,iVBORw0KGgo[A-Za-z0-9+/]+=*$/.test(thumbnail)){
            item.thumbnail=thumbnail
            budget-=thumbnail.length
          }
          return item
        })}
    }
    if(op==='inspect'&&inspect){
      const r=await request(()=>window.toolRequest('game',p,{operation:'Inspect'}),false)
      const facts=[],files=[]
      const flag=(label,v)=>{if(typeof v==='boolean')facts.push(label+(v?' · Yes':' · No'))}
      if(r.hytale){
        flag('Downloader present',r.hytale.downloader)
        flag('Server present',r.hytale.server)
        flag('Assets present',r.hytale.assets)
      }
      if(r.fika){
        flag('Fika installed',r.fika.installed)
        flag('Auto-start enabled',r.fika.enabled)
      }
      const rows=r.pz?.mods||r.files
      if(Array.isArray(rows)){
        facts.push(rows.length+(r.pz?' mods':' files'))
        for(const row of rows.slice(0,80)){
          const name=row.name||row.id
          if(safe(name)&&name.length<=96&&!/[\\/:]/.test(name)){
            files.push({name})
            facts.push(name+(typeof row.enabled==='boolean'?(row.enabled?' · Enabled':' · Disabled'):''))
          }
        }
      }
      return {facts,files,fika:r.fika?{installed:!!r.fika.installed,enabled:!!r.fika.enabled}:undefined,
        hytale:r.hytale?{server:!!r.hytale.server,assets:!!r.hytale.assets,downloader:!!r.hytale.downloader}:undefined}
    }
    if(op==='players'){
      const r=await request(()=>window.serverRequest('players',p))
      if(r.pending)return {pending:true,players:[]}
      return {players:r.players.filter(x=>safe(x)&&x.trim()&&x.length<=96&&!/[\\/]/.test(x)).slice(0,256)}
    }
    if(op==='check'&&protocols.includes(args.protocol)){
      const protocol=args.protocol
      const r=await request(()=>window.serverRequest('Transport',p,{protocol,verbose:false}))
      if(r.protocol!==protocol||!r.message)reject()
      return {protocol,elapsedMs:Math.round(Number(r.elapsedMs)||0)}
    }
    if((op==='command'||op==='chat')&&args.confirmed===true&&route!=='Disabled'&&line(args.text,2048)&&args.text.trim()){
      const r=await request(()=>window.serverRequest('send',p,{mode:op,text:args.text.trim(),route:'Auto',verbose:false}))
      if(r.outcome!=='adapter_returned'||!r.route)reject()
      event(p,op==='chat'?'Game chat adapter returned.':'Game command adapter returned.')
      return {outcome:'adapter_returned'}
    }
    reject()
  }

  async function socialTask(op,prefix,args={},device,stillAuthorized){
    if(['discord-connect','discord-disconnect'].includes(op)){
      if(args.confirmed!==true)throw Error()
      const connect=op==='discord-connect'
      const before=await window.discordRequest('Get')
      if(before.connected===connect)throw Error()
      if(!await stillAuthorized())throw Error()
      await window.discordRequest(connect?'Connect':'Disconnect')
      if(!await stillAuthorized())throw Error()
      return socialTask('discord-list','',{},device,stillAuthorized)
    }
    const discord=op==='discord-list'||op==='discord-send'
    const send=op==='discord-send'||op==='agents-chat'
    const fail=()=>{throw Error('Chat request could not be confirmed.')}
    if(!discord&&!send&&op!=='agents-list')fail()
    if(!args||typeof args!=='object'||Array.isArray(args)||Object.keys(args).some(k=>!send||!['id','text'].includes(k)))fail()
    if(send&&(typeof args.id!=='string'||typeof args.text!=='string'||!args.text.trim()||args.text.length>(discord?2000:8000)))fail()
    const clean=(s,n)=>typeof s==='string'?s.replace(/https?:\/\/[^\s/]+\/api\/(?:v\d+\/)?webhooks\/\S+|\bsk-[\w-]{16,}|\b[\w-]{23,28}\.[\w-]{6}\.[\w-]{25,}|\b(?:bearer|password|token|api[_ -]?key)\s*[:= ]\s*\S+/gi,'[hidden]').slice(0,n):''
    try{
      if(discord){
        const state=await window.discordRequest('Get'),s=state.settings
        const routes=s.channels?.length?s.channels:[{id:s.channelId}]
        const targets=routes.filter(c=>typeof c.id==='string'&&/^\d{15,20}$/.test(c.id)).map(c=>({
          id:c.id,name:clean(state.channelNames?.[c.id]||c.name,100)||c.id
        }))
        if(state.hasWebhook)targets.push({id:'webhook',name:'Webhook'})
        if(send){
          if(!targets.some(t=>t.id===args.id)||(args.id!=='webhook'&&!state.connected))fail()
          if(!await stillAuthorized())fail()
          await window.discordRequest('Send',{channelId:args.id,text:args.text.trim(),expectedRevision:state.settingsRevision})
          return {sent:true}
        }
        const messages=(state.messages||[]).filter(m=>targets.some(t=>t.id===m.channelId)).slice(-30).map(m=>({
          id:m.channelId,author:clean(m.author,80),text:clean(m.text||m.embed?.title||m.embed?.description,2000),time:Number.isSafeInteger(m.time)?m.time:clean(m.time,40)
        }))
        return {connected:!!state.connected,targets,messages}
      }
      const names=new Map([['hermes','Hermes'],['local','Local LLM'],['grok','Grok'],['claude','Claude'],['codex','Codex'],['chatgpt','ChatGPT']])
      const {providers}=await window.agentRequest('Get')
      const targets=providers.filter(p=>names.has(p.provider)&&p.model&&(['local','hermes'].includes(p.provider)?p.endpoint:p.hasKey))
        .map(p=>({id:p.provider,name:names.get(p.provider)}))
      if(!send)return {targets}
      if(!targets.some(t=>t.id===args.id))fail()
      if(!await stillAuthorized())fail()
      const reply=await window.agentRequest('Chat',{provider:args.id,prompt:args.text.trim()})
      if(!reply?.text||typeof reply.text!=='string')fail()
      return {text:clean(reply.text,24000)}
    }catch(error){throw Object.assign(Error('Chat request could not be confirmed.'),{reported:error?.reported===true})}
  }

  async function manageTask(op,prefix,args){
    const requireValid=ok=>{if(!ok)throw Error('Refresh and review the saved settings.')}
    const recordValue=v=>v&&typeof v==='object'&&Object.getPrototypeOf(v)===Object.prototype
    const fields=(...keys)=>requireValid(recordValue(args)&&Object.keys(args).length===keys.length&&keys.every(k=>Object.hasOwn(args,k)))
    const integer=(v,min,max)=>Number.isSafeInteger(v)&&v>=min&&v<=max
    const saved=p=>typeof p.prefix==='string'&&/^[A-Z0-9_-]{1,32}$/.test(p.prefix)&&typeof p.setup?.revision==='string'&&/^[A-F0-9]{64}$/i.test(p.setup.revision)
    requireValid(!serverLost&&recordValue(args))
    if(op==='profile'||op==='update'){
      const p=profiles.find(p=>p.prefix===prefix&&saved(p))
      requireValid(p)
      const limits={auto:null,boot:null,useIntervals:null,retries:[0,50],restartDelay:[0,300],restart:[1,2147483647],
        save:[1,2147483647],warning:[0,1440],idleFirst:[0,10080],idleEmpty:[0,10080]}
      const valid=(k,v)=>Object.hasOwn(limits,k)&&(limits[k]?integer(v,...limits[k]):typeof v==='boolean')
      if(op==='update'){
        fields('revision','changes')
        const {revision,changes}=args
        requireValid(recordValue(changes)&&Object.keys(changes).length&&Object.entries(changes).every(([k,v])=>valid(k,v)))
        const editor=p.editor
        requireValid(revision===p.setup.revision&&editor&&!editor.saving&&!p.pending&&!serverBatch&&
          !Object.values(editor.drafts).some(d=>Object.keys(d).length)&&![document,...p.windows].some(w=>[...w.querySelectorAll('.eccEditor')].some(el=>el.editorProfile===p)))
        editor.saving=true
        try{
          const next=await window.updateStoredProfile(p,changes)
          requireValid(profiles.includes(p)&&revision===p.setup.revision&&next.revision)
          p.setup=next
          for(const k of Object.keys(changes))editor.s[k]=next[k]
          p.auto=next.auto
          if('auto' in changes||'restart' in changes)p.restart=Date.now()+next.restart*60000
          if('save' in changes)p.save=Date.now()+next.save*60000
          if(sim===p)display()
        }finally{editor.saving=false}
      }else fields()
      const settings={}
      for(const k of Object.keys(limits))if(valid(k,p.setup[k]))settings[k]=p.setup[k]
      return {revision:p.setup.revision,settings}
    }
    requireValid(prefix===''&&['schedules','save','pause','resume','delete'].includes(op))
    const editing=Object.hasOwn(args,'id')
    const identity=editing?['id','version']:[]
    if(editing)requireValid(typeof args.id==='string'&&/^[a-f0-9]{32}$/.test(args.id)&&integer(args.version,1,Number.MAX_SAFE_INTEGER))
    if(op==='schedules')fields()
    else if(op==='save'){
      fields(...identity,'prefix','profileRevision','kind','due','repeat','minutes')
      requireValid(profiles.some(p=>saved(p)&&p.prefix===args.prefix&&p.setup.revision===args.profileRevision)&&
        ['Start','Stop','Restart'].includes(args.kind)&&['Once','Daily','Weekly','Interval'].includes(args.repeat)&&
        integer(args.due,Date.now()+1,32503680000000)&&(args.repeat==='Interval'?integer(args.minutes,1,525600):args.minutes===0))
    }else fields('id','version')
    const data=await window.operationRequest(op==='schedules'?'List':op[0].toUpperCase()+op.slice(1),op==='save'?{...args,enabled:true}:args)
    return {profiles:profiles.filter(saved).map(p=>({prefix:p.prefix,revision:p.setup.revision})),
      schedules:data.schedules.map(({id,version,prefix,kind,due,repeat,minutes,enabled})=>({id,version,prefix,kind,due,repeat,minutes,enabled}))}
  }



  // Resolve selections on the host. The browser never supplies filenames, native
  // request bodies, config hashes, credentials or arbitrary download locations.
  const modViews=new WeakMap(),modBusy=new WeakSet(),modIdentifying=new WeakSet()
  function modTarget(prefix){
    if(typeof prefix!=='string'||!/^[A-Z0-9_-]{1,32}$/i.test(prefix))return
    const [p,duplicate]=profiles.filter(item=>item.prefix?.toUpperCase()===prefix.toUpperCase())
    if(!duplicate&&p?.prefix===prefix&&/^[a-f0-9]{64}$/i.test(p.setup?.revision))return p
  }
  const modStopped=p=>fresh(p)&&!p.online&&!p.launcherPending&&!serverBatch&&!serverLocked(p)
  async function modsTask(op,prefix,args={},device,stillAuthorized){
    const reject=()=>{throw Error('Refresh Mods and review the selected server.')}
    const p=modTarget(prefix)
    if(!p||typeof device!=='string'||!device||!args||typeof args!=='object'||Array.isArray(args)||modBusy.has(p))reject()
    const game=p.id
    if(!['hy','pz','spt','mc'].includes(game)){
      if(op==='list')return {game:'unsupported'}
      reject()
    }
    // Browsing in a second tab must not replace the first tab's reviewed selection.
    const views=modViews.get(p)||new Map(),rev=version(p)
    for(const [id,entry] of views)if(entry.until<=Date.now()||entry.rev!==rev||entry.prefix!==prefix||entry.game!==game)views.delete(id)
    const view=views.get(args.version)
    const valid=()=>modTarget(prefix)===p&&p.id===game&&version(p)===rev
    const write=!['list','search','details','identify'].includes(op)
    const history=op==='details'&&['mc','hy','spt'].includes(game)&&
      (args.section==='Downloads'||game!=='spt'&&args.section==='Updates')
    const packTask=game==='mc'&&view?.pack&&['details','install'].includes(op)&&args.section==='ServerPack'
    if(op==='identify'&&!['mc','hy'].includes(game))reject()
    if((op!=='list'||args.version!=null)&&(!view||view.device!==device))reject()
    if(game==='mc'&&!['list','search','identify'].includes(op)&&!history&&!packTask)reject()
    if(write&&(args.confirmed!==true||!modStopped(p)||!(packTask?view.stageAllowed:view.editable)))reject()
    const page=args.page??1
    if(!Number.isSafeInteger(page)||page<1||page>10000)reject()
    const safeText=(x,limit)=>typeof x==='string'&&x.length<=limit&&!/[\p{Cc}\p{Cf}\u2028\u2029\\/:]|password|secret|token|api.?key|bearer |[a-f0-9]{48}/iu.test(x)?x:''
    const clean=x=>safeText(x,200)
    const description=x=>safeText(x,1200)
    const number=x=>/^[1-9]\d{0,12}$/.test(String(x))?String(x):''
    const workshop=x=>typeof x==='string'&&/^[1-9]\d{0,19}$/.test(x)?x:''
    const project=x=>number(x)&&Number(x)<=2147483647?Number(x):null
    const operation={pz:'PzMod',hy:'Hytale',spt:'SptMod',mc:'Mod'}[game]
    async function request(action,params={}){
      if(stillAuthorized&&!await stillAuthorized())reject()
      if(!valid()||write&&!modStopped(p))reject()
      const payload=action==='Inspect'?{operation:'Inspect'}:{operation:action==='History'||action==='Identify'||(game==='hy'&&action==='Search'&&params.automatic)?'Mod':operation,op:action,...params}
      const {result}=await window.toolRequest('game',p,payload)
      if(!valid()||!result||result.profileRevision&&result.profileRevision!==p.setup.revision)reject()
      return result
    }
    const busy=op==='identify'?modIdentifying:modBusy
    if(busy.has(p)||write&&modIdentifying.has(p))reject()
    busy.add(p)
    try{
      if(op==='identify'){
        const result=await request('Identify',{gameVersion:view.gameVersion,loader:view.loader,automatic:true})
        if(result.needsKey)return {items:[],needsKey:true,message:clean(result.message)}
        if(!Array.isArray(result.items))reject()
        const items=[]
        for(const m of result.items){
          const key=view.keys.get((m.disabled?'off:':'on:')+m.name)
          if(!key)continue
          const status=['Current','Update available','Unmatched','Unchecked'].includes(m.status)?m.status:'Unknown'
          items.push({key,projectId:project(m.projectId),fileId:project(m.fileId),latestId:project(m.latestId),
            current:clean(m.current),latest:clean(m.latest),status,update:status==='Update available'&&m.update===true,
            displayName:clean(m.displayName),author:clean(m.author),description:description(m.description),release:clean(m.release)})
        }
        return {items,message:clean(result.message)}
      }
      if(op==='list'){
        const start=(page-1)*60
        const listing=s=>({game,version:s.id,editable:s.editable,items:s.items.slice(start,start+60),
          downloads:s.downloads.slice(start,start+60),page,total:s.items.length,pack:s.pack,stageAllowed:s.stageAllowed,
          more:Math.max(s.items.length,s.downloads.length)>start+60})
        if(view)return listing(view)
        const delegated=device==='desktop-agent'&&(game==='hy'||game==='spt')
        const r=await request(game==='spt'?'List':game==='hy'?'Files':'Inspect',delegated?{reviewPage:page}:game==='hy'?{reviewUpdates:true}:{})
        const rows=game==='mc'?r.minecraft?.mods:game==='pz'?r.pz?.mods:game==='spt'?r.inventory?.installed:r.files.filter(m=>m.kind==='mod')
        if(!Array.isArray(rows))reject()
        const editable=game!=='mc'&&modStopped(p)&&(game!=='pz'||!!r.pz.configHash)
        const state={rev,device,prefix,game,id:crypto.randomUUID(),until:Date.now()+600000,editable,targets:new Map(),results:new Map()}
        if(game==='pz'){
          state.hash=r.pz.configHash
          state.subscribed=new Set(rows.filter(m=>m.subscribed).map(m=>m.workshopId))
        }
        const items=[],downloads=[]
        if(game==='mc'||game==='hy'){
          state.keys=new Map()
          state.gameVersion=clean(r.minecraft?.version)
          state.loader=clean(r.minecraft?.loader)
        }
        for(const m of rows){
          const enabled=m.enabled===true,name=clean(game==='spt'?m.folder:m.name)
          const row={name:name||'Unnamed mod',enabled,canToggle:false,key:crypto.randomUUID(),
            release:clean(m.version),author:clean(m.author),description:description(m.description),displayName:clean(m.displayName)}
          if(Number.isSafeInteger(m.size)&&m.size>=0)row.bytes=m.size
          state.keys?.set((enabled?'on:':'off:')+m.name,row.key)
          if(game==='mc'){
            row.projectId=project(m.projectId)
            row.fileId=project(m.providerFileId)
          }else{
            const target={enabled}
            if(game==='pz'){
              row.modId=clean(m.id)
              row.workshopId=workshop(m.workshopId)
              row.installed=!!m.installed
              row.subscribed=!!m.subscribed
              if(!m.ambiguous&&row.modId&&(enabled||m.installed)&&(!m.workshopId||row.workshopId))
                target.toggle={configHash:state.hash,modId:row.modId,workshopId:row.workshopId}
            }else if(game==='spt'){
              if(!m.partial&&!m.protected&&number(m.projectId)&&(m.receiptVerified===true||m.source?.startsWith('https://sp-mod.com/mod/'+m.projectId+'/'))){
                row.forgeId=number(m.projectId)
                row.receiptVerified=m.receiptVerified===true
                state.results.set(row.key,{id:row.forgeId,name:row.name})
              }
              row.review=clean(m.review)
              row.components=(Array.isArray(m.components)?m.components:[]).slice(0,32).map(c=>({version:clean(c.version),product:clean(c.product)})).filter(c=>c.version)
              row.scope=['Server','Client','Headless'].includes(m.scope)?m.scope:'Unknown'
              // Client and headless changes need the host's local target review.
              if(row.scope==='Server'&&m.canToggle===true&&!m.warning&&name&&name!=='.'&&name!=='..'){
                target.toggle={folder:m.folder,scope:'Server'}
              }
            }else if(name&&m.fileId){
              target.toggle={fileId:m.fileId}
              row.projectId=project(m.projectId)
              row.current=m.current===true
              row.failed=m.link==='Check failed'
              if(row.projectId&&!row.current&&!row.failed&&/^[A-F0-9]{64}$/.test(m.reviewHash))
                target.update={fileId:m.fileId,projectId:row.projectId,reviewHash:m.reviewHash}
            }
            // Keep reviewed bytes private to the local worker. No digest goes to a model or a LAN listing.
            if(delegated&&target.toggle){
              if(/^[A-F0-9]{64}$/.test(m.reviewHash))target.toggle.reviewHash=m.reviewHash
              else delete target.toggle
            }
            row.canToggle=editable&&!!target.toggle&&typeof m.enabled==='boolean'
            if(!row.canToggle)delete target.toggle
            state.targets.set(row.key,target)
          }
          items.push(row)
        }
        if(game==='spt')for(const d of (r.downloads||[])){
          const modId=number(d.modId),versionId=number(d.versionId)
          if(!modId||!versionId)continue
          const name=clean(d.name)||'Forge '+modId
          const listing=d.name==='Missing download receipt'?undefined:crypto.randomUUID()
          if(listing)state.results.set(listing,{id:modId,name})
          downloads.push({name,listing,release:clean(d.version)||versionId,spt:clean(d.spt),modId,versionId})
        }
        if(views.size>=32)views.delete(views.keys().next().value)
        views.set(state.id,state)
        modViews.set(p,views)
        const pack=game==='mc'&&r.minecraft.protectedPack?{
          name:clean(r.minecraft.packName),release:clean(r.minecraft.packVersion),
          inferred:r.minecraft.packNameSource==='folder'||r.minecraft.packVersionSource==='folder',
          minecraft:clean(r.minecraft.version),loader:clean(r.minecraft.loader),loaderVersion:clean(r.minecraft.loaderVersion),
          conflict:r.minecraft.packConflict===true,projectId:project(r.minecraft.packProjectId),fileId:project(r.minecraft.packFileId)
        }:undefined
        state.pack=pack
        state.stageAllowed=!!pack&&!pack.conflict&&modStopped(p)
        state.items=items
        state.downloads=downloads
        return listing(state)
      }
      if(packTask){
        if(op==='install'){
          const plan=view.packPlan
          if(!plan||args.key!==plan.key)reject()
          views.delete(view.id)
          const result=await request('Apply',{...plan.params,job:crypto.randomUUID()})
          if(result.cancelled||!result.transactionId)reject()
          return {updated:true,project:plan.project}
        }
        delete view.packPlan
        if(args.listing){
          const id=view.packProjects?.get(args.listing)
          if(!id)reject()
          view.packFiles=new Map()
          const data=await request('Versions',{projectId:String(id),packs:true})
          if(!Array.isArray(data.versions))reject()
          const items=data.versions.slice(0,60).map(v=>{
            const key=crypto.randomUUID(),file=project(v.id)
            const available=!!file&&v.available===true&&v.comparison!=='Recorded release'&&
              view.stageAllowed&&(!view.pack.projectId||view.pack.projectId===id)
            if(available)view.packFiles.set(key,{projectId:String(id),fileId:String(file)})
            return {key,id:String(file),name:clean(v.name)||'File '+file,version:clean(v.packVersion),
              status:clean(v.comparison)||'Verify version',available}
          })
          return {items,comparison:clean(data.comparison),project:id}
        }
        const target=view.packFiles?.get(args.key)
        if(!target||!modStopped(p))reject()
        const params={targets:[target],packs:true,updatePack:true,gameVersion:'',loader:'',optional:[]}
        const {plan}=await request('Plan',{...params,job:crypto.randomUUID()})
        if(!plan?.ok||!plan.token||!plan.changes?.length||plan.issues?.length)
          return {blocked:true,reason:clean(plan?.issues?.[0])||'Cannot update this server. Check the archive and local mod history.'}
        if(!Number.isSafeInteger(plan.oldJarCount)||plan.oldJarCount<0)reject()
        const key=crypto.randomUUID()
        // Only release a one-use approval after the browser can show every removal.
        const zip=project(plan.changes[0].fileId)
        if(!zip||String(plan.changes[0].projectId)!==target.projectId||!clean(plan.packGameVersion)||!clean(plan.packLoader)||
          !Array.isArray(plan.removedJars)||plan.removedJars.length>1024||plan.removedJars.some(name=>!clean(name)||!/[.]jar(?:[.]disabled)?$/i.test(name)))
          return {blocked:true,reason:'The complete removal list or compatible archive could not be verified for this browser. Review the pack on the server PC.'}
        if(plan.requiresProjectConfirmation)params.confirmedProjectId=target.projectId
        view.packPlan={key,params:{...params,token:plan.token},project:target.projectId}
        return {key,project:target.projectId,oldJarCount:plan.oldJarCount,removedJars:plan.removedJars,zip,
          packGameVersion:plan.packGameVersion,packLoader:plan.packLoader,requiresProjectConfirmation:!!plan.requiresProjectConfirmation}
      }
      if(history){
        const {history:records}=await request('History')
        if(!Array.isArray(records))reject()
        const start=(page-1)*20
        if(args.section==='Updates'){
          const seen=new Set(),items=[],kind=game==='mc'?'Minecraft':'Hytale'
          for(const entry of records){
            if(entry.Kind!==kind||entry.Status!=='Installed'||entry.PackId)continue
            for(const m of entry.Packages||[]){
              const id=project(m.ProjectId)
              if(!id||seen.has(id))continue
              seen.add(id)
              if(m.State==='Disabled'||m.State==='Removed')continue
              items.push({id:String(id),name:clean(m.Name)||'Project '+id,fileId:project(m.FileId)})
            }
          }
          return {items:items.slice(start,start+20),page,more:items.length>start+20}
        }
        const kinds={mc:['Minecraft','MinecraftPack'],hy:['Hytale','HytalePack'],spt:['SptServer','SptClient']}
        const items=records.slice(start,start+20).map(entry=>({
          Kind:kinds[game].includes(entry.Kind)?entry.Kind:'Unknown',
          Status:['Installed','Restored','Interrupted'].includes(entry.Status)?entry.Status:'Unknown',
          CreatedUtc:Number.isFinite(Date.parse(entry.CreatedUtc))?new Date(entry.CreatedUtc).toISOString():'',
          Files:Number.isSafeInteger(entry.Files)?entry.Files:0,RestartRequired:entry.RestartRequired===true,
          Packages:(entry.Packages||[]).slice(0,8).map(m=>({Name:clean(m.Name)})).filter(m=>m.Name)
        }))
        return {items,page,more:records.length>start+20}
      }
      if(op==='search'){
        const query=clean(args.query).trim()
        const browse=args.query===''
        if(!query&&!browse||query.length>100||game==='hy'&&!browse&&page!==1)reject()
        if(game==='mc'||game==='hy'&&browse){
          if(page>200)reject()
          const packs=args.packs===true&&!!view.pack
          view.packProjects=new Map()
          delete view.packFiles
          delete view.packPlan
          if(game==='hy')view.market=new Map()
          const result=await request('Search',{query,page,packs,...(browse?{automatic:true}:{})})
          if(result.needsKey)return {items:[],page,more:false,needsKey:true}
          if(!Array.isArray(result.items))reject()
          const tags=values=>Array.isArray(values)?values.slice(0,8).map(clean).filter(Boolean).join(', '):''
          const items=[]
          for(const m of result.items.slice(0,25)){
            const id=project(m.id)
            if(!id)continue
            const key=crypto.randomUUID()
            if(packs)view.packProjects.set(key,id)
            if(game==='hy')view.market.set(key,{id,name:clean(m.name)})
            items.push({key,id:String(id),name:clean(m.name)||'Project '+id,author:clean(m.author),
              category:clean(m.category),description:description(m.summary),loader:tags(m.loaders),version:tags(m.gameVersions),
              side:['Server','Client','Both'].includes(m.side)?m.side:'Unknown',
              downloads:Number.isSafeInteger(m.downloads)&&m.downloads>=0?m.downloads:undefined})
          }
          return {items,page,more:page<200&&result.more===true}
        }
        const r=await request('Search',game==='hy'?{query}:game==='pz'?{query,category:'All',page}:{query,page})
        const market=game==='hy'?{items:r.projects}:game==='pz'?r.market:r.forge
        const items=[]
        view.market=new Map()
        delete view.detail
        for(const m of market.items.slice(0,60)){
          const id=game==='hy'?project(m.projectId):game==='pz'?workshop(m.workshopId):number(m.id)
          if(!id)continue
          const key=crypto.randomUUID(),name=clean(m.name)||'Listing '+id
          view.market.set(key,{id,name})
          const description=typeof m.description==='string'?m.description:m.summary
          items.push({key,id,name,description:safeText(description?.slice?.(0,1200),1200),
            category:clean(m.category)||clean(Array.isArray(m.tags)?m.tags.slice(0,4).join(', '):''),
            author:clean(m.author),downloads:Number.isSafeInteger(m.downloads)&&m.downloads>=0?m.downloads:undefined})
        }
        return {items,page,more:!!market.more}
      }
      const target=view.targets.get(args.key),listing=view.market?.get(args.listing)||view.results.get(args.listing)
      if(op==='details'&&game==='spt'&&listing){
        const {forge}=await request('Versions',{modId:listing.id})
        const releases=[]
        view.detail={versions:new Map()}
        for(const v of forge.versions.slice(0,60)){
          const versionId=number(v.id)
          if(!versionId)continue
          const key=crypto.randomUUID()
          // Restricted files are visible for comparison but cannot become download targets.
          const restricted=!!v.restricted
          if(!restricted)view.detail.versions.set(key,{modId:listing.id,versionId})
          const required=Array.isArray(v.required)?v.required.slice(0,32).map(dep=>clean(dep?.name)||number(dep?.id)).filter(Boolean):undefined
          releases.push({key,versionId,release:clean(v.version)||versionId,spt:clean(v.spt),restricted,
            reason:clean(v.reason),description:description(v.description),fika:clean(v.fika),required})
        }
        return {name:listing.name,modId:listing.id,releases}
      }
      if(op==='details'&&game==='pz'){
        const workshopId=listing?.id||workshop(args.workshopId)
        if(!workshopId)reject()
        const {item}=await request('Details',{workshopId})
        if(item.workshopId!==workshopId)reject()
        const ids=item.mods.slice(0,80).map(m=>clean(m.id)).filter(id=>id&&!id.includes(';'))
        const missing=item.dependencies.filter(id=>!view.subscribed.has(id))
        const key=crypto.randomUUID()
        view.detail={key,workshopId,ids,ready:!missing.length}
        return {key,name:clean(item.name)||'Workshop '+workshopId,workshopId,ids,
          updated:number(item.updated)&&Number(item.updated)<1e11?Number(item.updated):undefined,
          missing:missing.slice(0,32).map(workshop).filter(Boolean),warnings:item.warnings.slice(0,8).map(clean).filter(Boolean)}
      }
      if(!write)reject()
      // Consume this review even if the native worker fails or times out.
      modViews.delete(p)
      if((op==='enable'||op==='disable')&&target?.toggle&&target.enabled===(op==='disable')){
        await request(game==='hy'?'Toggle':op==='enable'?'Enable':'Disable',target.toggle)
      }else if(op==='download'&&game==='spt'&&view.detail?.versions.has(args.key)){
        await request('Download',view.detail.versions.get(args.key))
      }else if(op==='install'&&game==='pz'&&view.detail?.ready&&args.key===view.detail.key){
        const ids=args.ids
        if(!Array.isArray(ids)||!ids.length||ids.length>80||new Set(ids).size!==ids.length||ids.some(id=>!view.detail.ids.includes(id)))reject()
        await request('Add',{workshopId:view.detail.workshopId,configHash:view.hash,modIds:ids})
      }else if(op==='link'&&game==='hy'&&listing&&target?.toggle){
        await request('Link',{fileId:target.toggle.fileId,projectId:listing.id})
      }else if(op==='check'&&game==='hy'){
        const r=await request('CheckMods')
        return {ok:true,failed:Number(r.failedChecks)||0}
      }else if(op==='update'&&game==='hy'&&target?.update){
        await request('UpdateMod',target.update)
      }else reject()
      return {ok:true}
    }finally{busy.delete(p)}
  }

  async function launchTask(op,prefix,args,device,stillAuthorized){
    const check=ok=>{if(!ok)throw Error('Refresh the saved launcher settings.')}
    const record=v=>v&&typeof v==='object'&&Object.getPrototypeOf(v)===Object.prototype
    const revision=v=>typeof v==='string'&&/^[a-f0-9]{64}$/i.test(v)
    const p=profiles.find(item=>item.prefix===prefix)
    check(['inspect','update','apply','restore'].includes(op)&&record(args)&&!serverLost&&
      typeof prefix==='string'&&/^[A-Z0-9_-]{1,32}$/.test(prefix)&&revision(p?.setup?.revision))
    const editor=p.editor
    const editors=()=>[document,...p.windows].flatMap(w=>[...w.querySelectorAll('.eccEditor')]).filter(el=>el.editorProfile===p)
    const editable=()=>!!editor&&fresh(p)&&!p.online&&!p.recoveryDue&&!serverBatch&&!serverLocked(p)&&
      !Object.values(editor.drafts).some(d=>Object.keys(d).length)&&!editors().length
    const priorities=['Default','Idle','Below normal','Normal','Above normal','High']
    const ranges={capacity:[1,9999],port:[1,65535],poll:[1,300],cpu:[1,100],memory:[1,100],
      StartupTimeoutSeconds:[p.id==='pz'?600:1,2147483647],BlockStartIfRamPercentUsed:[0,100],
      BlockStartIfFreeRamBelowGB:[0,2147483647],SaveWaitSeconds:[0,600],GracefulStopSeconds:[10,480]}
    const flags=['monitor','backup','drain','CaptureOutput','DisableFileTail','RestPollOnlyWhenRunning']
    const batch=()=>/\.bat$/i.test(p.setup.executable)
    function allowed(key,v){
      if(key==='priority')return priorities.includes(v)
      if(flags.includes(key))return typeof v==='boolean'
      if(key==='ram'||key==='minRam'){
        const heap=(batch()&&p.setup.launch==='Managed copy')||(/\.jar$/i.test(p.setup.executable)&&p.setup.launch!=='Original')
        return heap&&(p.id==='mc'||p.id==='hy'&&key==='ram')&&(v===''||Number.isInteger(v)&&v>=1&&v<=512)
      }
      if(!Object.hasOwn(ranges,key))return false
      const [min,max]=ranges[key]
      return Number.isFinite(v)&&(key.startsWith('BlockStartIf')||Number.isInteger(v))&&v>=min&&v<=max
    }
    const current=rev=>profiles.includes(p)&&p.prefix===prefix&&p.setup.revision===rev&&!serverLost
    async function inspect(){
      const rev=p.setup.revision
      const result=await window.profileMaintenance(p,'launcher','inspect')
      check(current(rev))
      return result
    }
    let detail
    if(op==='inspect'){
      check(!Object.keys(args).length)
      detail=await inspect()
    }else{
      const rev=args.revision
      check(args.confirmed===true&&rev===p.setup.revision&&editable()&&Object.keys(args).length===(op==='update'?3:2))
      const changes=args.changes
      if(op==='update'){
        check(record(changes)&&Object.keys(changes).length&&Object.entries(changes).every(([key,v])=>allowed(key,v)))
        const {minRam,ram}={...p.setup,...changes}
        if('minRam' in changes||'ram' in changes)check(!ram||!minRam||minRam<=ram)
      }else{
        check(batch())
        const before=await inspect()
        check(await stillAuthorized()&&current(rev)&&before[op==='apply'?'canApply':'canRestore']===true&&editable())
      }
      editor.saving=true
      try{
        if(op==='update'){
          const next=await window.updateStoredProfile(p,changes)
          check(current(rev)&&revision(next?.revision))
          p.setup=next
          for(const key of Object.keys(changes))editor.s[key]=next[key]
          if('capacity' in changes)p.capacity=next.capacity
          check(await stillAuthorized()&&current(next.revision))
          detail=await inspect()
        }else{
          detail=await window.profileMaintenance(p,'launcher',op)
          check(profiles.includes(p)&&p.prefix===prefix&&revision(p.setup.revision))
          editor.s.launch=p.setup.launch
        }
      }finally{
        editor.saving=false
        for(const el of editors()){
          el.inert=false
          el.dispatchEvent(new CustomEvent('settingsSaved',{detail:p}))
        }
        if(sim===p)display()
      }
    }
    // Only project typed settings and native verdicts. Keep all paths, arguments and messages local.
    const settings={}
    for(const key of ['priority','minRam','ram',...Object.keys(ranges),...flags]){
      const value=p.setup[key]
      if(allowed(key,value)||key==='priority'&&value==='Realtime')settings[key]=value
      else if(Object.hasOwn(ranges,key))settings[key]=null
      else if(flags.includes(key)&&value==null)settings[key]=false
    }
    return {revision:p.setup.revision,settings,editable:editable(),startupMinimum:ranges.StartupTimeoutSeconds[0],
      state:['Original','Direct','Pending','Changed','Ready','Unsupported'].includes(detail.state)?detail.state:'Unknown',
      forwarding:['direct','all','partial','none'].includes(detail.argumentForwarding)?detail.argumentForwarding:'unknown',
      canApply:batch()&&detail.canApply===true,canRestore:batch()&&detail.canRestore===true}
  }


  async function integrationTask(op,prefix,args,device,stillAuthorized){
    const check=ok=>{if(!ok)throw Error('Reload the integration settings and review the request.')}
    const fields=(obj,...keys)=>check(obj&&typeof obj==='object'&&!Array.isArray(obj)&&Object.keys(obj).length===keys.length&&keys.every(k=>Object.hasOwn(obj,k)))
    const safe=(s,max)=>typeof s==='string'&&s.length<=max&&!/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]|\/api\/(?:v\d+\/)?webhooks\/|\bsk-[\w-]{16,}|\b[\w-]{23,28}\.[\w-]{6}\.[\w-]{25,}|\b(?:bearer|password|token|secret|api[_ -]?key)\s*[:= ]\s*\S+|(?:[a-z]:\\|\\\\|file:\/\/)|https?:\/\/[^/\s]*@/i.test(s)
    const write=['embed-send','reply-save','reply-delete','reply-batch','provider-save'].includes(op)
    check(!prefix&&(write||['embeds','replies','providers'].includes(op)))
    if(write)check(args.confirmed===true&&safe(args.revision,128)&&args.revision)
    else fields(args)
    if(op==='providers'||op==='provider-save'){
      const local=id=>id==='hermes'||id==='local'
      const address=s=>{
        if(!s)return s===''
        if(typeof s!=='string'||!/^(?:https?:\/\/)?(?:localhost|127(?:\.\d{1,3}){3}|10(?:\.\d{1,3}){3}|192\.168(?:\.\d{1,3}){2}|172\.(?:1[6-9]|2\d|3[01])(?:\.\d{1,3}){2}|\[::1\])(?::\d{1,5})?\/?$/i.test(s))return false
        const u=new URL(s.includes('://')?s:'http://'+s)
        return u.port!=='0'&&/^(?:localhost|127\.|10\.|192\.168\.|172\.(?:1[6-9]|2\d|3[01])\.|\[::1\])/i.test(u.hostname)
      }
      const {providers}=await window.agentRequest('Get')
      const choices=providers.filter(p=>['hermes','local','grok','claude','codex','chatgpt'].includes(p.provider)).map(p=>{
        check(safe(p.model,128)&&address(p.endpoint)&&safe(p.revision,128)&&p.revision)
        return {provider:p.provider,revision:p.revision,model:p.model,endpoint:local(p.provider)?p.endpoint:'',hasKey:!!p.hasKey}
      })
      if(!write)return {providers:choices}
      fields(args,'revision','confirmed','provider','model','endpoint','key','clearKey')
      const {provider,model,endpoint,key,clearKey}=args
      const old=choices.find(p=>p.provider===provider)
      check(old&&args.revision===old.revision&&safe(model,128)&&!/\s{2}|[\r\n\t]/.test(model)&&
        typeof clearKey==='boolean'&&typeof key==='string'&&/^[!-~]{0,4096}$/.test(key)&&!(clearKey&&key))
      check(local(provider)?address(endpoint):endpoint==='')
      if(local(provider)){
        // Never forward a stored credential to a different API address.
        if(old.hasKey&&endpoint!==old.endpoint)check(clearKey||key)
        if(key||old.hasKey&&!clearKey){
          check(endpoint)
          const dest=new URL(endpoint.includes('://')?endpoint:'http://'+endpoint)
          check(dest.protocol==='https:'||/^(?:localhost|127\.|\[::1\])/i.test(dest.hostname))
        }
      }
      check(await stillAuthorized())
      await window.agentRequest('Save',{provider,model,endpoint,key,clearKey,expectedRevision:old.revision})
      return {saved:true}
    }
    // Native Send and Save recheck the revision before changing the account.
    const state=write&&discordState?.settingsRevision===args.revision?discordState:await window.discordRequest('Get')
    const s=state.settings,revision=state.settingsRevision
    check(safe(revision,128)&&revision&&(!write||revision===args.revision))
    const targets=(s.channels?.length?s.channels:[{id:s.channelId,replies:true}]).filter(c=>/^\d{15,20}$/.test(c.id)).map(c=>{
      const name=state.channelNames?.[c.id]||c.name
      return {id:c.id,name:safe(name,100)&&name||c.id,replies:!!c.replies}
    })
    const botName=safe(state.botName,100)?state.botName:'ECC'
    if(op==='embeds')return {revision,targets,connected:!!state.connected,botName}
    function card(e,strict,manual=false){
      if(!e)return null
      if(strict)fields(e,'title','description','color','footer','image','thumbnail','fields')
      const {title,description,color,footer,image,thumbnail}=e
      const media=v=>{
        if(v===''||v==='patch'||manual&&v==='upload')return true
        check(safe(v,1024)&&!/[\\\s]|[?&#](?:sig(?:nature)?|key|auth|access_token|token|x-amz-[^=]+)=/i.test(v))
        const url=new URL(v)
        return url.protocol==='https:'&&!url.username&&!url.password
      }
      check(safe(title,256)&&safe(description,4096)&&safe(footer,2048)&&typeof color==='string'&&/^#[a-f0-9]{6}$/i.test(color)&&media(image)&&media(thumbnail))
      const rows=e.fields??[]
      check(Array.isArray(rows)&&rows.length<=25)
      let used=title.length+description.length+footer.length
      const list=rows.map(f=>{
        if(strict)fields(f,'name','value','inline')
        const {name,value,inline}=f
        check(safe(name,256)&&name.trim()&&safe(value,1024)&&value.trim()&&typeof inline==='boolean')
        used+=name.length+value.length
        return {name,value,inline}
      })
      check(used<=6000&&((title+description+footer).trim()||image||thumbnail||list.length))
      return {title,description,color,footer,image,thumbnail,fields:list}
    }
    if(op==='embed-send'){
      const hasMedia=Object.hasOwn(args,'attachments')
      fields(args,'revision','confirmed','channelId','text','embed',...(hasMedia?['attachments']:[]))
      check(state.connected&&targets.some(c=>c.id===args.channelId)&&safe(args.text,2000)&&args.embed)
      const embed=card(args.embed,true,true),slots=['image','thumbnail'].filter(k=>embed[k]==='upload')
      check(hasMedia===!!slots.length)
      if(hasMedia){
        fields(args.attachments,...slots)
        for(const k of slots){
          const content=args.attachments[k]
          check(typeof content==='string'&&content.length>0&&content.length<=2796204&&content.length%4===0)
        }
      }
      check(await stillAuthorized())
      await window.discordRequest('Send',{channelId:args.channelId,text:args.text,embed,expectedRevision:revision,...(hasMedia?{attachments:args.attachments}:{})})
      return {sent:true}
    }
    const aiReady=!!s.aiModel
    function rule(r,strict){
      if(strict)fields(r,'id','enabled','trigger','match','response','cooldown','channelId','ai','embed',...['category','roleIds'].filter(k=>Object.hasOwn(r,k)))
      const {id,enabled,trigger,match,response,cooldown,ai}=r,channelId=r.channelId??''
      const category=r.category??'',roleIds=r.roleIds??[]
      check(safe(category,64)&&Array.isArray(roleIds)&&roleIds.length<=32&&new Set(roleIds).size===roleIds.length&&
        roleIds.every(id=>typeof id==='string'&&/^\d{15,20}$/.test(id)))
      check(typeof id==='string'&&typeof enabled==='boolean'&&typeof ai==='boolean'&&safe(trigger,120)&&trigger.trim()&&
        ['exact','contains'].includes(match)&&Number.isInteger(cooldown)&&cooldown>=1&&cooldown<=86400&&
        safe(response,1800)&&(response.trim()||r.embed&&!ai)&&(channelId===''||targets.some(c=>c.id===channelId)))
      if(strict&&ai&&enabled)check(aiReady)
      return {id,enabled,trigger,match,response,cooldown,channelId,ai,embed:card(r.embed,strict),category,roleIds}
    }
    if(!write){
      const rules=s.replies.map(r=>{
        try{return rule(r,false)}catch{return {restricted:true}}
      })
      return {revision,targets,rules,aiReady,botName,commandPrefix:safe(s.commandPrefix,8)?s.commandPrefix:'!'}
    }
    if(op==='reply-batch'){
      fields(args,'revision','confirmed','change')
      const change=args.change,importing=['add','replace'].includes(change.mode)
      fields(change,'mode',importing?'rules':'ids')
      const touched=new Set()
      if(importing){
        check(Array.isArray(change.rules)&&change.rules.length<=1000)
        change.rules=change.rules.map(r=>{
          const clean=rule(r,true)
          check(!clean.trigger.startsWith(s.commandPrefix||'!'))
          touched.add(window.eccReplies.keyOf(clean.id))
          return clean
        })
      }else{
        check(Array.isArray(change.ids)&&change.ids.length<=1000)
        for(const id of change.ids)touched.add(window.eccReplies.keyOf(id))
      }
      for(const r of s.replies)if(touched.has(window.eccReplies.keyOf(r.id)))rule(r,false)
      const replies=window.eccReplies.merge(s.replies,change)
      check(await stillAuthorized())
      await window.discordRequest('Save',{replyRules:true,expectedRevision:revision,settings:{...s,replies}})
      return {saved:true}
    }
    const deleting=op==='reply-delete'
    fields(args,'revision','confirmed',deleting?'id':'rule')
    const next=deleting?null:rule(args.rule,true),id=deleting?args.id:next.id
    const replies=s.replies.slice()
    if(id===''){
      check(!deleting&&replies.length<1000)
      replies.push({...next,id:crypto.randomUUID()})
    }else{
      const index=replies.findIndex(r=>r.id===id)
      check(index>=0)
      rule(replies[index],false)
      if(deleting)replies.splice(index,1)
      else replies[index]=next
    }
    check(await stillAuthorized())
    await window.discordRequest('Save',{replyRules:true,expectedRevision:revision,settings:{...s,replies}})
    return {saved:true}
  }



  // Keep paths, config contents and workshop metadata out of prompts. Re-read
  // and check the reviewed version before using the standard save pipeline.
  let fileReviews=new Map()
  const agentSettings=new Map([['pvp','Pvp'],['force-gamemode','ForceGamemode'],['allow-flight','Flight'],['allow-nether','Nether']])
  const agentModActions=new Map([['pz','Mod'],['hy','HytaleMod'],['spt','SptMod']])
  // Compare the local inventory row and the editor's private target together.
  // Random row keys change on every read and never identify a file by themselves.
  function agentModChoice(p,view,index){
    const item=view.items[index]
    const target=modViews.get(p)?.get(view.version)?.targets.get(item?.key)
    if(!item?.canToggle||!target?.toggle||view.game!==p.id||
       p.id==='pz'&&!item.installed||p.id==='spt'&&item.scope!=='Server'||p.id==='hy'&&item.name==='Unnamed mod')return
    const {key,...details}=item
    const name=p.id==='pz'?item.modId+' · '+item.name+(item.workshopId?' · '+item.workshopId:''):item.name+(item.release?' · '+item.release:'')
    return {kind:(item.enabled?'Disable':'Enable')+agentModActions.get(p.id),name,index,page:view.page,
      signature:JSON.stringify([details,target.toggle])}
  }
  function reviewedBoolean(text,key){
    if(!agentSettings.has(key)||/\\(?:\r|\n)|^[^#!=:\r\n]*\\|[\u2028\u2029]/m.test(text))throw Error()
    const rows=text.split(/\r\n?|\n/).filter(row=>row.trimStart().toLowerCase().startsWith(key))
    if(!rows.length)return null
    if(rows.length!==1||![key+'=true',key+'=false'].includes(rows[0]))throw Error()
    return rows[0]===key+'=true'
  }
  window.agentFileChoices=async(prefix,page=1)=>{
    fileReviews.clear()
    const p=modTarget(prefix)
    if(!p||!modStopped(p))throw Error()
    const revision=p.setup.revision,choices=new Map()
    let more=false
    if(agentModActions.has(p.id)){
      const view=await modsTask('list',prefix,{page},'desktop-agent')
      more=view.more
      for(const [index,item] of view.items.entries()){
        const choice=agentModChoice(p,view,index)
        if(choice)choices.set(item.key,choice)
      }
    }else if(p.id==='mc'){
      const matches=(await window.configRequest('list',p)).files.filter(f=>f.name==='server.properties')
      if(matches.length!==1)throw Error()
      const fileId=matches[0].fileId
      const {document:d}=await window.configRequest('read',p,{fileId})
      for(const [key,action] of agentSettings){
        const enabled=reviewedBoolean(d.text,key)
        if(enabled!=null)choices.set(crypto.randomUUID(),{kind:(enabled?'Disable':'Enable')+action,name:'server.properties · '+key,key,fileId,hash:d.revision})
      }
    }else throw Error()
    if(!modStopped(p)||p.setup.revision!==revision)throw Error()
    fileReviews=choices
    return {more,items:[...choices].map(([destination,item])=>{
      Object.assign(item,{prefix,revision,game:p.id})
      return {destination,revision,kind:item.kind,name:item.name}
    })}
  }
  // Only the local UI consumes the owner's one-time receipt. All actual
  // mutations still use the same validation and persistence as manual edits.
  const spentApprovals=new Map()
  window.applyAgentReceipt=async(receipt,active)=>{
    const {prefix,kind,revision,destination,id,expires,pid,started}=receipt
    const p=profiles.find(item=>item.prefix===prefix)
    // Consume before any asynchronous refresh. Disable, expiry, or a replacement
    // launch during that refresh must stop the final write, even after approval.
    const current=()=>active()&&Date.now()<expires&&profiles.includes(p)&&!serverLocked(p)&&p.setup?.revision===revision&&
      (pid===0?started===0&&modStopped(p):p.online&&p.pid===pid&&p.started===started)
    const now=Date.now()
    for(const [key,until] of spentApprovals)if(until<=now)spentApprovals.delete(key)
    if(receipt.status!=='authorized'||!p||!Number.isSafeInteger(expires)||!Number.isSafeInteger(pid)||!Number.isSafeInteger(started)||
       !/^[a-f0-9]{32}$/.test(id)||spentApprovals.has(id)||typeof active!=='function'||!current())throw Error()
    spentApprovals.set(id,expires)
    if(fileReviews.has(destination)){
      const file=fileReviews.get(destination)
      fileReviews.clear()
      if(modTarget(prefix)!==p||!modStopped(p)||prefix!==file.prefix||revision!==file.revision||kind!==file.kind||p.id!==file.game)throw Error()
      if(agentModActions.has(p.id)){
        const view=await modsTask('list',prefix,{page:file.page},'desktop-agent')
        const fresh=agentModChoice(p,view,file.index)
        if(!fresh||fresh.kind!==kind||fresh.signature!==file.signature||!current())throw Error()
        const result=await modsTask(kind.startsWith('Enable')?'enable':'disable',prefix,{key:view.items[file.index].key,version:view.version,confirmed:true},'desktop-agent')
        if(!result.ok)throw Error()
      }else{
        const fileId=file.fileId
        const {document:d}=await window.configRequest('read',p,{fileId})
        const enabled=kind.startsWith('Enable'),key=file.key
        if(!current()||d.revision!==file.hash||reviewedBoolean(d.text,key)!==(!enabled))throw Error()
        const text=d.text.replace(new RegExp('^'+key+'=(true|false)','m'),key+'='+enabled)
        const {document:saved}=await window.configRequest('save',p,{fileId,revision:d.revision,text,changes:[]})
        if(!saved.backup||reviewedBoolean(saved.text,key)!==enabled)throw Error()
      }
      return
    }
    if(!p.online)throw Error()
    if(kind==='EnableAutoRestart'||kind==='DisableAutoRestart'){
      const auto=kind==='EnableAutoRestart'
      const result=await manageTask('update',prefix,{revision,changes:{auto}})
      if(result.settings.auto!==auto)throw Error()
    }else if(kind==='ScheduleRestart'){
      const due=Date.now()+1800000
      const result=await manageTask('save','',{prefix,profileRevision:revision,kind:'Restart',due,repeat:'Once',minutes:0})
      if(!result.schedules.some(s=>s.prefix===prefix&&s.enabled&&s.kind==='Restart'&&s.due===due))throw Error()
    }else if(kind==='DiscordNotice'){
      await socialTask('discord-send','',{id:destination,text:'ECC is reviewing maintenance for '+prefix+'. No shutdown has been scheduled by this notice.'},null,current)
    }else throw Error()
  }
  // Owner-only numeric history. Resolve configuration hashes locally.
  async function performanceTask(op,prefix,args){
    if(prefix||!window.planningRequest)throw Error()
    if(op==='History'&&['hour','day','week','month'].includes(args.range)&&
        (args.prefix===''||modTarget(args.prefix)))
      return window.planningRequest(op,{prefix:args.prefix,range:args.range})
    if(op!=='Capacity'||!Array.isArray(args.targets)||!args.targets.length||args.targets.length>32)throw Error()
    const targets=args.targets.map(row=>{
      const p=modTarget(row.prefix)
      if(!p||p.online||p.pending||p.shutdown||p.unknown||p.launcherPending)throw Error()
      return {prefix:p.prefix,revision:p.setup.revision}
    })
    return window.planningRequest(op,{targets})
  }
  async function workspaceTask(data){
    const start=performance.now()
    let result={ok:false}
    try{
      if(!Number.isSafeInteger(data.expires)||data.expires<=Date.now())throw Error()
      const {family,op,args,device}=JSON.parse(data.revision)
      // Never turn a browser operation name into a native message type.
      const run=family==='performance'?performanceTask:family==='game'?gameTask:family==='social'?socialTask:family==='manage'?manageTask:
        family==='mods'?modsTask:family==='launcher'?launchTask:family==='integration'?integrationTask:null
      if(!run||!args||Array.isArray(args)||typeof args!=='object')throw Error()
      // The host retains the original session and scope. A reply authorizes
      // only the next step, never a send after another asynchronous lookup.
      const stillAuthorized=async()=>{
        const until=Date.now()+5000
        const reply=await window.eccLanRequest('CheckWorkspace','',{workspace:data.id})
        return reply?.allowed===true&&Date.now()<until
      }
      if(!await stillAuthorized()||data.expires<=Date.now())throw Error()
      const view=await run(op,data.prefix,args,device,stillAuthorized)
      result={ok:true,view:view??{}}
    }catch(error){
      result.reported=error?.reported===true
      window.eccDiagnostic?.('DEBUG','Browser tools','Desktop could not confirm the browser operation. Review the affected view.')
    }finally{
      host.postMessage({type:'lan.result',id:data.id,result})
      window.eccDiagnostic?.('PERF','Browser tools','Desktop tool request',performance.now()-start)
    }
  }
  host.addEventListener('message',({data})=>{
    if(data?.type==='lan.settings'){
      const req=requests.get(data.id)
      if(!req)return
      clearTimeout(req.timer);requests.delete(data.id)
      if(data.error)req.reject(Error(data.error))
      else req.resolve(data.result)
    }else if(data?.type==='lan.dispatch'){
      if(data.action==='workspace'){void workspaceTask(data);return}
      let result
      try{
        // Tray mode suspends the normal UI timer. Share a pending poll
        // with every browser and refuse actions against expired snapshots.
        if(document.hidden&&data.action==='status'&&profiles.some(p=>!p.observedAt||Date.now()-p.observedAt>2000))pollServers()
        result=dispatch(data)
      }
      catch{result={ok:false,error:'Desktop unavailable. Check ECC.'};window.eccDiagnostic('ERROR','Desktop','LAN control request failed.')}
      host.postMessage({type:'lan.result',id:data.id,result})
    }
  })
}
if(nativeProfiles&&window.chrome?.webview)attachLanControls(window.chrome.webview)
function logServer(p,message,level='INFO'){
  record(message,level,p.name)
  record(p.name+' · '+message,level,'Program')
}
function lanAllowed(p,action){
  const row=p.lan
  return !!row?.revision&&row.canControl===true&&row.allowed?.includes(action.toLowerCase())&&
    row['can'+action]===true&&headerStatusFresh(p,serverStatusError,Date.now())
}
if(window.eccLan){
  const lan=window.eccLan
  let previousLogs=new Map(),scope
  lan.statusFailed=err=>{statusFailed(err||{});display()}
  lan.applySnapshot=data=>{
    if(!Array.isArray(data?.servers))throw Error('No LAN server status received.')
    const now=Date.now(),delta=Number.isFinite(data.sampledAt)?now-data.sampledAt:0
    // Tear down open windows and cached data if the accessible profile set
    // or permissions changed. Never reassign a window to a different server.
    const identity=JSON.stringify([data.username,data.role,data.showLogs,data.servers.map(s=>
      [s.prefix,s.gameId,s.canLogs,s.allowed,s.tools]).sort((a,b)=>a[0].localeCompare(b[0]))])
    if(scope&&scope!==identity){location.reload();return}
    scope=identity
    serverStatusError=''
    statusFailures=statusRetryAt=0
    const byPrefix=new Map(profiles.map(p=>[p.prefix,p]))
    for(const s of data.servers){
      let p=byPrefix.get(s.prefix)
      if(!p){
        const id=gameTemplates.some(g=>g.id===s.gameId)?s.gameId:'custom'
        p=window.registerPreviewProfile({id,prefix:s.prefix,profile:s.name,capacity:s.capacity,revision:s.revision},true)
        byPrefix.set(s.prefix,p)
      }
      const changed=p.online!==!!s.online||p.setup.revision!==s.revision||p.hostStarted!==s.started
      p.lan=s
      p.setup.revision=s.revision
      p.profile=p.setup.profile=s.name
      p.capacity=p.setup.capacity=s.capacity
      p.checked=true
      p.observedAt=now
      p.online=!!s.online
      p.unknown=s.status==='Unknown'
      p.launcherPending=s.status==='Launcher open'
      p.logAvailable=s.canLogs||s.tools?.includes('chat')||s.tools?.includes('commands')||false
      p.pid=null
      if(!s.online)p.started=0
      else if(!p.started||p.hostStarted!==s.started){
        const parts=/^(\d+):(\d\d):(\d\d)$/.exec(s.uptime)
        p.started=Number.isFinite(s.started)?s.started+delta:parts?now-(+parts[1]*3600+ +parts[2]*60+ +parts[3])*1000:0
      }
      p.hostStarted=s.started
      // Keep tool identity stable but compare roster timestamps in the same clock as this snapshot.
      p.rosterStart=Number.isFinite(s.started)?s.started+delta:p.started
      p.cpu=s.cpu??null
      p.ram=s.ram??null
      p.players=s.players??null
      p.playersObserved=Number.isFinite(s.playersObserved)?s.playersObserved+delta:null
      p.playersUntil=Number.isFinite(s.playersUntil)?s.playersUntil+delta:null
      p.history=[1,2].map(i=>(s.history||[]).map(point=>({time:point[0]+delta,value:point[i]})))
      if(p===sim)series.splice(6,2,...p.history)
      if(changed){updateGameTools(p);if(p===sim)notifyState(p);else p.stateChanged=true}
    }
    const received=new Map(),freshLines=[]
    for(const l of data.logs||[]){
      const key=l.id||JSON.stringify([l.source,l.time,l.level,l.text])
      const old=previousLogs.get(key)
      if(!old&&!received.has(key))freshLines.push(l)
      else if(old&&l.id&&(l.text!==old.text||l.level!==old.level)){
        // The host updates one summary during each ten-second bucket.
        const queued=queuedRows.find(item=>item.lanId===key)
        if(queued){queued.text=l.text;queued.level=l.level}
        const entry=logs.find(item=>item.lanId===key)
        if(entry){
          entry.message=l.text;entry.level=l.level
          entry.text=[entry.time,l.level,entry.source,l.text].join(' ')
          entry.row.className='entry '+l.level.toLowerCase()
          updateDisplayText(entry.row.children[1].firstChild,l.level)
          updateDisplayText(entry.row.children[3].firstChild,l.text)
        }
      }
      received.set(key,l)
    }
    previousLogs=received
    for(const l of freshLines.sort((a,b)=>(a.stamp||0)-(b.stamp||0))){
      const source=byPrefix.get(l.source)?.name||l.source
      if(source&&typeof l.text==='string')queuedRows.push({source,text:l.text,time:l.time||'',level:l.level||'INFO',lanId:l.id})
    }
    if(queuedRows.length)schedulePendingLogs()
    syncServerTabs()
    updateChat()
    lan.onMetrics?.(data)
    display()
  }
}
function acceptServers(servers){
  // A late snapshot cannot restore ownership after losing the server worker.
  if(serverLost)return
  if(!Array.isArray(servers))throw Error('No server status received.')
  const live=new Map(servers.map(s=>[s.prefix,s]))
  if(serverStatusError)record('Server status updates have resumed.','INFO','Program')
  serverStatusError=''
  statusRetryAt=statusFailures=0
  for(const p of profiles){
    const s=live.get(p.prefix)
    const wasRunning=p.online,oldPid=p.pid,hadLauncher=p.launcherPending
    p.checked=true
    p.observedAt=Date.now()
    p.unknown=!!s?.unknown
    p.launcherPending=!!s?.launcherPending
    p.launcherPids=s?.launcherPids||[]
    p.gamePids=s?.gamePids||[]
    p.gameIdentity=s?.gameIdentity
    p.online=!!s?.online&&!p.launcherPending
    p.shutdown=p.launcherPending?{phase:'launcher',message:s.launcherMessage||'Game exited. Check the remaining launcher before starting again.'}:s?.shutdown||null
    p.logAvailable=s?.logAvailable
    p.device=s?.device
    const joinable=p.login?.joinable&&oldPid===s?.pid
    p.login=s?.login
    if(!p.pending&&p.login?.joinable&&!joinable)logServer(p,'Joinable confirmed · PID '+s.pid)
    p.pid=p.online?s.pid:0
    if(!p.unknown){
      if(p.online&&(!wasRunning||oldPid!==p.pid))globalThis.eccLanState?.(p.prefix,'Server process running.')
      else if(wasRunning&&!p.online)globalThis.eccLanState?.(p.prefix,p.launcherPending?'Game exited. Launcher open.':'Server offline.')
      if(p.online&&p.login?.joinable&&!joinable)globalThis.eccLanState?.(p.prefix,'Joinable confirmed.')
    }
    p.started=p.online?s.started:0
    if(p.id==='hy')syncServerLogin(p)
    p.cpu=s?.cpu??null
    p.ram=s?.ram??null
    p.tree=s?.tree??null
    p.players=s?.players??null
    p.playersObserved=s?.playersObserved
    p.playersUntil=s?.playersUntil
    p.nextSave=s?.nextSave
    p.nextRestart=s?.nextRestart
    p.restartWaiting=s?.restartWaiting
    p.idleDue=s?.idleDue
    p.idleState=s?.idleState
    const history=p===sim?series.slice(6):(p.history??=[[],[]])
    for(const [i,value] of [p.cpu,p.ram].entries()){
      if(oldPid!==p.pid)history[i].length=0
      if(p.online)window.eccGraphs.push(history[i],value,p.observedAt)
    }
    const released=hadLauncher&&!p.launcherPending&&!p.online&&!p.unknown&&!p.shutdown
    if(wasRunning!==p.online||oldPid!==p.pid||released){
      if(released){
        p.serverError=''
        logServer(p,'Launcher closed. Server is offline.','INFO')
        window.eccDiagnostic?.('CONTEXT','Server Control','Verified launcher exit. Cleared the pending launcher warning.')
      }else if(!p.pending&&!p.unknown)logServer(p,p.online?'Running · PID '+p.pid:'Process exited.',p.online?'INFO':'WARN')
      if(!p.online&&!p.unknown&&!p.shutdown&&!p.pending)p.serverError=''
      updateGameTools(p)
      if(p===sim)notifyState(p)
      else p.stateChanged=true
    }
  }
  syncServerTabs()
  updateChat()
}
function statusFailed(err){
  if(serverLost)return
  serverLost=err.serverLost===true
  const first=!serverStatusError
  serverStatusError=serverLost
    ?'ECC lost contact with Server Control. Servers may still be running. Check Task Manager for remaining server processes before restarting ECC or starting another copy.'
    :'ECC cannot check server status. Server controls are paused while ECC tries again.'
  if(first||serverLost)record(serverStatusError,'ERROR','Program')
  for(const p of profiles)p.updateLogin?.()
  if(!serverLost)statusRetryAt=performance.now()+Math.min(30000,1000*2**Math.min(++statusFailures,5))
  syncServerTabs()
  updateChat()
  if(serverLost)display()
}
function pollServers(){
  if(window.eccLan)return
  if(!nativeProfiles||!profiles.length||!window.serverRequest||serverLost)return
  if(serverPoll)return serverPoll
  if(performance.now()<statusRetryAt)return
  serverPoll=window.serverRequest('status').then(reply=>acceptServers(reply.servers))
    .catch(statusFailed).finally(()=>{serverPoll=null;display()})
  return serverPoll
}
function serverExclusion(action,p){
  if(!window.serverRequest)return 'Desktop server service unavailable.'
  if(!profiles.includes(p))return 'Profile removed.'
  if(window.eccLan&&!lanAllowed(p,action))return 'This action is unavailable for this account or server state.'
  if(p.pending)return 'An operation is already pending.'
  if(p.editor?.saving)return 'Profile save in progress.'
  if(p.shutdown)return shutdownStage(p).detail
  if(serverLocked(p))return 'Process status unverified.'
  if(action==='Start'&&p.online)return 'Already running.'
  if(action!=='Start'&&!p.online)return 'Already stopped.'
  if(action!=='Stop'&&!p.setup?.revision)return 'Reload the saved profile.'
  return ''
}
function confirmServers(action,targets,bulk=false){
  if(dialog.open){record('Finish the open confirmation first.','WARN','Program');return}
  const skipped=[],seen=new Set()
  targets=targets.filter(p=>{
    const reason=seen.has(p.prefix)?'Duplicate selection.':serverExclusion(action,p)
    seen.add(p.prefix)
    if(reason)skipped.push({p,reason})
    return !reason
  })
  const selected=targets.map(p=>({p,pid:p.pid,started:p.started,gameIdentity:p.gameIdentity,revision:p.setup.revision}))
  $('dialog h2').textContent=action+' '+(targets.length===1?targets[0].name:targets.length+' servers')+'?'
  const notice=action==='Start'?(window.eccLan?'This launches the saved programs on the ECC host.':'This launches the saved programs on this computer. Check that these servers are not already running elsewhere.'):
    'Connected players will be disconnected. Unsaved progress may be lost.'+(action==='Restart'?' ECC will relaunch the saved programs.':'')
  $('dialog p').textContent=notice+'\n\n'+targets.map(p=>p.profile+' ['+p.prefix+']'+(p.online&&p.pid?' · PID '+p.pid:'')+
    (action==='Stop'||window.eccLan?'':'\n'+p.setup.executable+' · '+p.setup.directory)).join('\n\n')
  if(!targets.length){
    $('dialog h2').textContent=action+' unavailable'
    $('dialog p').textContent='No eligible servers.'
  }else $('dialog p').textContent+=(action==='Start'?'\nEach saved launch is checked before dispatch.':'')+' See Operations → Queue for progress.'
  for(const {p,reason} of skipped)$('dialog p').textContent+='\nSkipped ['+p.prefix+'] · '+reason
  $('#confirm').textContent=targets.length?action:'Close'
  dialog.classList.add('serverConfirm')
  dialog.returnValue='cancel'
  dialog.onclose=()=>{
    dialog.classList.remove('serverConfirm')
    if(dialog.returnValue==='ok'&&selected.length)runServers(action,selected,skipped,bulk)
  }
  if(!window.eccLan&&action==='Start'&&selected.length)window.eccPlanning?.advise(dialog,$('#confirm'),targets)
  dialog.showModal()
}
async function runServers(action,selected,skipped=[],bulk=false){
  const counts={completed:0,failed:0,skipped:0,cancelled:0}
  selected=selected.filter(({p})=>{
    const reason=serverExclusion(action,p)
    if(reason)skipped.push({p,reason})
    return !reason
  })
  for(const {p,reason} of skipped){
    counts.skipped++
    logServer(p,action+' skipped · '+reason,'WARN')
    window.eccOperations.lifecycleJob(p.prefix,action).finish('Skipped',reason)
  }
  serverBatch++
  const began=performance.now(),interval=bulk?(action==='Start'?1500:250):0
  let nextDispatch=0,waiting=selected.length
  window.eccDiagnostic?.('DEBUG','Server Control',action+' accepted for review · '+waiting+' selected, '+interval+' ms minimum spacing.')
  try{
    for(const item of selected){
      item.job=window.eccOperations.lifecycleJob(item.p.prefix,action)
      item.p.pending='Queued';item.p.serverError=''
    }
    updateChat()
    display()
    await serverPoll
    for(const item of selected){
      const {p,pid,started,revision,job}=item
      let dispatched=false
      const changed=()=>serverStatusError||p.unknown||!p.checked||!profiles.includes(p)||pid!==p.pid||started!==p.started||
        (action!=='Start'&&item.gameIdentity!==p.gameIdentity)||revision!==p.setup.revision||p.editor?.saving||(action==='Start')===p.online
      try{
        // Classic batches pace dispatch, not completion. Long stops have already
        // consumed the interval. Never hold the browser thread while waiting.
        const delay=Math.ceil(nextDispatch-performance.now())
        if(!job.cancelled&&delay>0)await new Promise(resolve=>setTimeout(resolve,delay))
        waiting--
        if(job.cancelled)continue
        if(changed())throw Error('Profile or process changed. Review before retrying.')
        if(action==='Start'&&!window.eccLan){
          p.pending='Checking launch…'
          job.stage('Checking')
          display()
          const check=await window.serverRequest('Preflight',p,{lanTicket:item.lanTicket})
          acceptServers(check.servers)
          if(job.cancelled)continue
          if(!check.result?.eligible||changed())throw Error('Launch checks changed. Review before retrying.')
        }
        p.pending={Start:'Starting…',Stop:'Stopping…',Restart:'Restarting…'}[action]
        logServer(p,p.pending+(bulk?' · '+waiting+' waiting':''),'QUEUE')
        display()
        if(!job.stage('Running'))continue
        if(window.eccLan&&!lanAllowed(p,action))throw Error('Server access or readiness changed. Refresh before retrying.')
        dispatched=true
        nextDispatch=performance.now()+interval
        window.eccDiagnostic?.('CONTEXT','Server Control',action+' for '+p.prefix+' passed the profile and process checks. Sending one request.')
        if(window.eccLan){
          await window.eccLan.action(p.prefix,action.toLowerCase(),revision)
          counts.queued=(counts.queued||0)+1
          logServer(p,action+' queued by ECC. Waiting for the server result.','QUEUE')
          continue
        }
        const reply=await window.serverRequest(action,p,{lanTicket:item.lanTicket,gameIdentity:item.gameIdentity})
        // The worker may already have changed the process. A broken refresh
        // must never tell the operator to send that same command again.
        try{acceptServers(reply.servers)}
        catch{
          let confirmed=false
          if(Array.isArray(reply?.servers))for(const row of reply.servers){
            if(row?.prefix===p.prefix&&!row.unknown&&!row.launcherPending&&row.online===(action!=='Stop'))confirmed=true
          }
          if(confirmed)counts.completed++
          else counts.unconfirmed=(counts.unconfirmed||0)+1
          counts.refreshFailed=(counts.refreshFailed||0)+1
          p.unknown=true
          p.serverError=action+(confirmed?' confirmed by the worker':' returned without a confirmed process state')+
            ' · ECC could not apply the status update. Check Server Control and Operations history before sending another command.'
          logServer(p,p.serverError,'ERROR')
          window.eccDiagnostic?.('ERROR','Server Control',p.prefix+' · '+p.serverError)
          continue
        }
        // Snapshot lists owned jobs, so a stopped server can be absent. An
        // uncertain or disconnected worker cannot confirm either outcome.
        if(p.unknown||serverStatusError){
          counts.unconfirmed=(counts.unconfirmed||0)+1
          p.serverError=action+' returned without a verified process state. Wait for Server Control to confirm ownership before retrying.'
          logServer(p,p.serverError,'WARN')
          window.eccDiagnostic?.('CONTEXT','Server Control',p.prefix+' · '+p.serverError)
          continue
        }
        if(action==='Stop'?p.online:!p.online)throw Error('The requested process state was not reached.')
        counts.completed++
        logServer(p,p.launcherPending?p.shutdown.message:action==='Stop'?'Process stopped.':'Process started · PID '+p.pid+
          (p.login?.joinable?' · Joinable confirmed.':' · Joinability unverified.'))
      }catch(err){
        if(Array.isArray(err?.servers))try{acceptServers(err.servers)}catch{
          p.unknown=true
          window.eccDiagnostic?.('ERROR','Server Control',p.prefix+' · The failure response could not refresh process status. Wait for the next status check before retrying.')
        }
        if(job.cancelled)continue
        if(!dispatched){
          counts.skipped++
          job.finish('Skipped','Launch or process checks failed. See Program logs.')
        }else counts.failed++
        p.serverError=action+(dispatched?' failed · ':' skipped · ')+(err?.message||'Server Control returned no details. Check the worker entry in Journal and confirm process status before retrying.')
        logServer(p,p.serverError,dispatched?'ERROR':'WARN')
        window.eccDiagnostic?.(dispatched?'ERROR':'CONTEXT','Server Control',p.prefix+' · '+action+(dispatched?' request failed. Check process status and Journal before retrying.':' was skipped before dispatch. Review profile and launch checks.'))
      }finally{
        if(job.cancelled){
          counts.cancelled++
          job.finish('Cancelled','Cancelled before dispatch.')
          logServer(p,action+' cancelled before dispatch.')
        }else job.finish()
        p.pending='';item.finished=true;display()
      }
    }
    if(bulk){
      const summary=action+' · '+(window.eccLan?(counts.queued||0)+' queued':counts.completed+' process changes confirmed')+' · '+counts.skipped+' skipped · '+counts.failed+' failed · '+counts.cancelled+' cancelled'+
        (counts.unconfirmed?' · '+counts.unconfirmed+' unconfirmed':'')+(counts.refreshFailed?' · '+counts.refreshFailed+' status refresh errors':'')
      record(summary,counts.failed||counts.refreshFailed?'ERROR':counts.skipped||counts.unconfirmed?'WARN':'INFO','Program')
      if(!dialog.open){
        $('dialog h2').textContent=action+' results'
        $('dialog p').textContent=summary+'. See Operations → History and Program logs for details.'
        $('#confirm').textContent='Close'
        dialog.onclose=null
        dialog.showModal()
      }
    }
  }finally{
    serverBatch--
    window.eccDiagnostic?.('PERF','Server Control',action+' queue and worker time including checks, dispatch spacing and refresh.',performance.now()-began)
    for(const {p,job,finished} of selected){
      if(job&&!finished){job.finish('Interrupted','Check server status before retrying.');p.pending=''}
      updateGameTools(p)
    }
    updateChat();display();pollServers()
  }
  return counts
}
function lifecycle(action,p=sim){
  if(nativeProfiles)return confirmServers(action,[p])
  p.online=action!=='Stop'
  p.players=0
  if(p.online){
    p.pid++;p.started=Date.now()
    p.save=p.started+(p.editor?.s.save??5)*60000
    p.restart=p.started+(p.editor?.s.restart??360)*60000
  }
  updateGameTools(p)
  record(action+' completed in simulation.','INFO',p.name)
  if(p===sim)notifyState(p)
  else p.stateChanged=true
  record((p.gameName??p.name)+' ['+p.prefix+'] · '+action+' completed','QUEUE','Program')
  syncServerTabs()
  updateChat()
  display()
}
function bringTool(name){
  const w=[...desk.querySelectorAll('.window')].find(el=>el.dataset.name===name)
  if(w?.hidden)return w.restoreMinimized()
  if(w)w.dispatchEvent(new PointerEvent('pointerdown',{bubbles:true}))
  else if(shortcuts[name])openTool(name)
}
function notifyState(p){
  for(const el of desk.querySelectorAll('.eccEditor:not(.cfg)')){
    el.dispatchEvent(new CustomEvent('settingsSaved',{detail:p}))
  }
}
function startSelected(){
  const p=sim
  if(nativeProfiles)return confirmServers('Start',[p])
  if(p.id!=='hy'||p.authorized){lifecycle('Start');return}
  if(!p.downloaded){
    bringTool('Hytale Manager')
    record('Download and install the server before starting it.','WARN')
    return
  }
  const device=$('#device')
  const code='SRV-'+String(Date.now()).slice(-6)
  const expires=Date.now()+300000
  $('#device output').textContent=code
  $('#copyCode').textContent='Copy code'
  $('#copyCode').onclick=async()=>{
    try{await navigator.clipboard.writeText(code);$('#copyCode').textContent='Copied'}
    catch{$('#copyCode').textContent='Select code above'}
  }
  record('First server authorization · '+code+' · expires in 5 minutes.','INFO',p.name)
  device.returnValue='cancel'
  device.onclose=()=>{
    if(device.returnValue!=='ok')return
    if(Date.now()>=expires){record('Server code expired. Press Start for a new code.','WARN',p.name);return}
    p.authorized=true
    lifecycle('Start',p)
  }
  device.showModal()
}
function currentServerDevice(p){
  const d=p.device
  if(!d?.code||!p.online||serverLocked(p)||p.login?.joinable||p.login?.state!=='Pending'||d.expires&&Date.now()>=d.expires)return null
  const match=/^https:\/\/(?:oauth\.accounts\.hytale\.com\/oauth2\/device\/verify|accounts\.hytale\.com\/device)(?:\?user_code=([A-Za-z0-9-]{4,32}))?$/.exec(d.url)
  return match&&(!match[1]||match[1]===d.code)?d:null
}
function syncServerLogin(p){
  p.updateLogin?.()
  if(!p.unknown&&(!p.online||p.login?.joinable||['Succeeded','Failed','Cancelled','Expired'].includes(p.login?.state)))delete p.openedDevice
  const d=currentServerDevice(p)
  if(!d)return
  const key=[p.pid,p.started,d.code].join('/')
  if(p.openedDevice===key)return
  if(!p.updateLogin)serverLogin(p)
  p.openedDevice=key
  try{window.openDeviceLink(d.url)}catch{window.eccDiagnostic?.('WARN','Server login','Browser request failed. Use Copy URL.')}
}
function serverLogin(p){
  if(!p?.online||serverLocked(p)||p.id!=='hy')return
  if(p.updateLogin)return p.updateLogin()
  const pid=p.pid,started=p.started
  const dialog=document.createElement('dialog')
  dialog.className='serverLogin'
  dialog.innerHTML='<h2></h2><p>Server login is separate from downloader authorization.</p><p role="status"></p><output></output><div class="row"></div><p aria-live="polite"></p><div class="row"></div>'
  const [title,,status,code,links,notice,actions]=dialog.children
  title.textContent=p.profile+' ['+p.prefix+'] · Server login'
  const valid=()=>p.online&&p.pid===pid&&p.started===started&&!serverLocked(p)
  const device=()=>valid()?currentServerDevice(p):null
  function add(group,label,fn){
    const b=document.createElement('button')
    b.textContent=label;b.onclick=fn;group.append(b)
    return b
  }
  add(links,'Reopen in default browser',()=>{const d=device();if(d)window.openDeviceLink(d.url)}).className='primary'
  for(const key of ['url','code'])add(links,key==='url'?'Copy URL':'Copy code',async()=>{
    const d=device()
    if(!d)return
    try{await navigator.clipboard.writeText(d[key]);notice.textContent='Copied.'}
    catch{notice.textContent='Clipboard unavailable. Select the text above.'}
  })
  for(const [label,command] of [['Auth status','status'],['Device login','login device'],['Cancel login','cancel']]){
    add(actions,label,async()=>{
      if(!valid()||p.authBusy)return
      const start=performance.now()
      p.authBusy=true
      window.eccDiagnostic('DEBUG','Server login',label+' requested for '+p.prefix)
      try{
        await window.serverRequest('send',p,{mode:'command',text:'/auth '+command})
        notice.textContent='Request sent. Watch the server response in Live Logs.'
        window.eccDiagnostic('CONTEXT','Server login',label+' sent to the managed server.')
      }catch{
        notice.textContent='Request could not be confirmed. Check Live Logs before retrying.'
        window.eccDiagnostic('ERROR','Server login',label+' was not confirmed.')
      }finally{
        p.authBusy=false
        window.eccDiagnostic('PERF','Server login',label+' round trip',performance.now()-start)
      }
    }).dataset.command=command
  }
  add(actions,'Close',()=>dialog.close())
  const update=()=>{
    if(!p.unknown&&(!p.online||p.pid!==pid||p.started!==started||p.shutdown)){
      delete p.updateLogin
      dialog.close()
      return
    }
    const d=device()
    const confirmed=p.login?.joinable||p.login?.state==='Succeeded'
    if(confirmed&&dialog.open&&dialog.dataset.pending){
      delete p.updateLogin
      dialog.close()
      window.eccDiagnostic?.('CONTEXT','Server login','Hytale confirmed authorization. Closed the ECC approval dialog.')
      return
    }
    if(d||p.login?.state==='Pending')dialog.dataset.pending='true'
    const waiting=d||p.login?.state==='Pending'
    updateDisplayText(status,!valid()?'Waiting for server status…':confirmed?
      (p.login.joinable?'Authenticated and ready to join.':'Server authorization confirmed.'):
      p.device?.expires&&Date.now()>=p.device.expires?'Code expired. Select Device login to request another.':
      waiting?'Approve in your browser. Waiting for confirmation from Hytale…':p.login?.text||'Waiting for the server response.')
    for(const b of actions.children)if(b.dataset.command)b.disabled=!valid()||b.dataset.command==='login device'&&!!d
    links.hidden=!d
    links.style.display=d?'':'none'
    updateDisplayText(code,d?d.code+'\n'+d.url+(d.expires?'\nExpires '+new Date(d.expires).toLocaleTimeString():''):'')
  }
  p.updateLogin=update
  dialog.onclose=()=>{if(p.updateLogin===update)delete p.updateLogin;dialog.remove()}
  document.body.append(dialog)
  dialog.showModal()
  p.updateLogin()
}
function bindControl(){
  $('#serverAuth').onclick=()=>serverLogin(sim)
  control.querySelector('[data-tip="Close"]').onclick=()=>closeTool(control)
  manageWindow(control,control.querySelector('.winhead'))
  $('#start').onclick=startSelected
  for(const action of ['Stop','Restart']){
    $('#'+action.toLowerCase()).onclick=()=>{
      const p=sim
      if(nativeProfiles&&action==='Stop'&&!p.online&&p.recoveryDue){
        window.serverRequest('cancelrecovery',p).then(r=>acceptServers(r.servers)).catch(e=>logServer(p,e.message,'ERROR'))
        return
      }
      if(nativeProfiles)return confirmServers(action,[p])
      $('dialog h2').textContent=action+' '+p.name+'?'
      $('dialog p').textContent=p.players+' simulated players will disconnect from '+$('#profile').textContent+'. No real server will be affected.'
      $('#confirm').textContent=action
      dialog.returnValue='cancel'
      dialog.onclose=()=>{if(dialog.returnValue==='ok'&&sim===p)lifecycle(action,p)}
      dialog.showModal()
    }
  }
  if(nativeProfiles)$('#automatic').dataset.tip='Edit automatic restarts in Server Manager'
  $('#automatic').onclick=()=>{
    if(nativeProfiles){
      bringTool('Server Manager')
      desk.querySelector('[data-name="Server Manager"] [data-action="page:Automation"]')?.click()
      return
    }
    sim.auto=!sim.auto
    if(sim.auto)sim.restart=Date.now()+(sim.editor?.s.restart??360)*60000
    notifyState(sim)
    record('Automatic restarts '+(sim.auto?'enabled':'disabled'))
    display()
  }
}
function filterLogs(){
  $('#searchLogs')?.refresh?.()
}
function logExplorer(body,p){
  body.classList.add('logStudio')
  body.innerHTML='<header><strong></strong><small></small><button>Pause</button><button>Copy</button><button>Export</button><button>Clear view</button></header><div class="lxTabs" aria-label="Categories"></div><input id="searchLogs" type="search" placeholder="Search this server’s recent activity"><div class="results" tabindex="0"></div><button class="lxLatest" hidden>↓ Latest</button><aside hidden></aside>'
  const [head,tabs,search,panel,latest,detail]=body.children
  const [title,count,pause,copy,save,clear]=head.children
  title.textContent=p.prefix+' · Live'
  if(window.eccLan)search.placeholder='Search live activity · Private archives stay on the server PC'
  const kinds={All:'',Chat:'CHAT',Players:'PLAYERS',Commands:'COMMAND',Info:'INFO',Warnings:'WARN',Errors:'ERROR',Debug:'DEBUG',Performance:'PERF',Context:'CONTEXT'}
  // Leave the roles on the DOM so existing rows follow a palette preview without rebuilding the list.
  const colors=['var(--cyan,#47ebff)','var(--violet,#da9bff)','var(--palette-good,#51efaa)',
    'var(--palette-info,#72afff)','var(--palette-info,#94e0ff)','var(--palette-warn,#ffcf53)',
    'var(--palette-error,#ff738d)','var(--palette-info,#ff9d52)','var(--violet,#fa90da)','var(--cyan,#bdb9ff)']
  let tab='All',paused=null,rows=[],prior=[],lastKey='',cutoff=0
  let archive=null,job=null
  const belongs=l=>l.prefix?l.prefix===p.prefix:l.source===p.name
  if(!window.eccLan&&window.diagnosticsRequest&&p.setup?.revision){
    const tools=document.createElement('div')
    tools.className='lxTabs'
    tools.innerHTML='<label>From <input type="date"></label><label>Through <input type="date"></label><button>Search archive</button><button hidden>Live only</button><small role="status"></small>'
    search.after(tools)
    const [from,through]=tools.querySelectorAll('input'),[find,live]=tools.querySelectorAll('button'),status=tools.lastElementChild
    from.value=through.value=new Date().toLocaleDateString('sv-SE')
    const reset=()=>{archive=null;live.hidden=true;status.textContent='';paint(true)}
    live.onclick=from.onchange=through.onchange=reset
    find.onclick=async()=>{
      if(job){
        find.disabled=true
        try{await window.diagnosticsRequest('CancelJob',{job})}
        catch(e){status.textContent=e.message;find.disabled=false}
        return
      }
      const days=(through.valueAsNumber-from.valueAsNumber)/86400000
      if(!Number.isFinite(days)||days<0||days>30){status.textContent='Choose 1 to 31 consecutive days.';return}
      reset()
      const query=search.value.trim(),revision=p.setup.revision,prefix=p.prefix
      job=crypto.randomUUID()
      find.textContent='Cancel search'
      status.textContent='Reading local logs…'
      search.disabled=from.disabled=through.disabled=clear.disabled=true
      try{
        const result=await window.diagnosticsRequest('ArchiveSearch',{job,prefix,revision,from:from.value,through:through.value,query})
        if(!tools.isConnected||p.setup?.revision!==revision||p.prefix!==prefix)return
        const history=result.rows.map(l=>({...l,prefix,source:p.name,text:[l.time,l.level,p.name,l.message,l.fileDate?'[file date]':''].join(' ').trim()}))
        // Consume each overlapping occurrence once. Rows arriving after this snapshot stay live.
        const counts=new Map(),overlap=new Set()
        const identity=l=>l.time.slice(0,10)+' '+l.level+' '+l.message.replace(/^\[History\] /,'')
        for(const l of history)counts.set(identity(l),(counts.get(identity(l))||0)+1)
        for(const l of paused||logs){
          if(!belongs(l)||l.serial<=cutoff)continue
          const msg=identity(l)
          if(counts.get(msg)){counts.set(msg,counts.get(msg)-1);overlap.add(l.serial)}
        }
        archive={history,overlap,from:from.value,through:through.value}
        status.textContent=history.length+' archived · '+result.fallback+' using file date'+(result.limited?' · Partial results (scan or result limit)':'')+(query?' · Query “'+query+'”':'')
        live.hidden=false
        paint(true)
      }catch(e){status.textContent=e.message}
      finally{job=null;find.textContent='Search archive';find.disabled=search.disabled=from.disabled=through.disabled=clear.disabled=false}
    }
    clear.addEventListener('click',reset)
    search.placeholder='Filter activity or enter text before searching archives'
  }
  const nodes=new WeakMap()
  function paint(reset=false){
    const input=search.value.trim().toLowerCase(),key=tab+'\n'+input
    let data=(paused||logs).filter(l=>belongs(l)&&l.serial>cutoff)
    if(archive)data=archive.history.concat(data.filter(l=>{
      const day=l.time.slice(0,10)
      return !archive.overlap.has(l.serial)&&day>=archive.from&&day<=archive.through
    }))
    rows=data.filter(l=>{
      if(input&&!l.text.toLowerCase().includes(input))return false
      if(!kinds[tab]||l.level===kinds[tab])return true
      if(tab==='Players')return /\b(joined|connected|disconnected|left the game|players? online)\b/i.test(l.message)
      if(tab==='Commands')return /^(QUEUE|REPLY|CMD)$/.test(l.level)||/executed command/i.test(l.message)
      return tab==='Chat'&&/<[^>]+> /.test(l.message)
    })
    if(!reset&&key===lastKey&&prior.length===rows.length&&rows.at(-1)===prior.at(-1)&&rows[0]===prior[0]&&
        (!archive||rows.every((row,i)=>row===prior[i])))return
    const changed=key!==lastKey||reset,follow=latest.hidden
    const keep=changed?0:prior.indexOf(rows[0])
    if(changed||keep<0||!prior.length){panel.replaceChildren();prior=[];detail.hidden=true}
    else if(archive){
      // An expired live row may be in the middle of a list prefixed by history.
      let common=0
      while(common<prior.length&&prior[common]===rows[common])common++
      while(prior.length>common){panel.lastChild?.remove();prior.pop()}
    }
    else if(keep){for(let i=0;i<keep;i++)panel.firstChild?.remove();prior=prior.slice(keep)}
    count.textContent=rows.length+' matches'
    if(!rows.length)panel.textContent='No matching activity for '+p.name
    const batch=document.createDocumentFragment()
    for(let i=prior.length;i<rows.length;i++){
      const l=rows[i],node=document.createElement('button')
      node.style.setProperty('--lx',colors[Object.values(kinds).indexOf(l.level)]||colors[0])
      const time=document.createElement('time'),badge=document.createElement('b'),msg=document.createElement('span')
      time.textContent=l.time.slice(-8);badge.textContent=l.level
      const pos=input?l.message.toLowerCase().indexOf(input):-1
      if(pos<0)msg.textContent=l.message
      else{const mark=document.createElement('mark');mark.textContent=l.message.slice(pos,pos+input.length);msg.append(l.message.slice(0,pos),mark,l.message.slice(pos+input.length))}
      node.append(time,badge,msg);nodes.set(node,l);batch.append(node)
    }
    panel.append(batch)
    if(follow||changed){panel.scrollTop=panel.scrollHeight;latest.hidden=true}
    prior=rows;lastKey=key
  }
  panel.onclick=e=>{
    const l=nodes.get(e.target.closest('button'))
    if(l){detail.hidden=false;detail.textContent=l.text;const close=document.createElement('button');close.textContent='Close details';close.onclick=()=>detail.hidden=true;detail.prepend(close)}
  }
  panel.onscroll=()=>latest.hidden=panel.scrollHeight-panel.clientHeight-panel.scrollTop<5
  latest.onclick=()=>{panel.scrollTop=panel.scrollHeight;latest.hidden=true}
  Object.keys(kinds).forEach((name,i)=>{
    const b=document.createElement('button')
    b.textContent=name;b.dataset.category=name;b.style.setProperty('--lx',colors[i])
    b.setAttribute('aria-pressed',String(name===tab))
    b.onclick=()=>{tabs.querySelector('[aria-pressed=true]').setAttribute('aria-pressed','false');tab=name;b.setAttribute('aria-pressed','true');paint(true)}
    tabs.append(b)
  })
  pause.onclick=()=>{paused=paused?null:logs.slice();pause.textContent=paused?'Resume':'Pause';title.textContent=p.prefix+(paused?' · Paused':' · Live');paint(true)}
  clear.onclick=()=>{cutoff=(paused||logs).at(-1)?.serial||0;paint(true)}
  const text=()=>rows.map(l=>l.text).join('\n')
  copy.onclick=async()=>{try{await navigator.clipboard.writeText(text());count.textContent='Copied'}catch{count.textContent='Clipboard unavailable'}}
  save.onclick=()=>{const link=document.createElement('a');link.download=p.prefix+'-activity.txt';link.href=URL.createObjectURL(new Blob([text()],{type:'text/plain'}));link.click();setTimeout(()=>URL.revokeObjectURL(link.href),30000)}
  search.oninput=()=>paint(true)
  search.refresh=()=>{if(!paused)paint()}
  paint(true)
}
function closeTool(w){
  if(nativeProfiles&&window.eccReviewClose)return window.eccReviewClose(w,sim,w.dataset.name,()=>finishToolClose(w))
  finishToolClose(w)
}
function finishToolClose(w){
  if(nativeProfiles&&sim.tools?.[w.dataset.name]?.working==='Notes')return
  const returnFocus=w.contains(document.activeElement)
  updateToolShortcut(w,'closed')
  if(w===control){
    w.hidden=true
    w.classList.remove('window')
  }else{
    w.releaseMetrics?.()
    window.releaseDesktopWindow?.(w)
    const tool=sim.tools?.[w.dataset.name]
    if(tool){tool.loading=null;tool.loaded=null;delete tool.paint;delete tool.notice}
    if(w.dataset.name==='Config Editor'&&sim.editor?.workspace){
      delete sim.editor.workspace.paint
      delete sim.editor.workspace.setBusy
    }
    w.remove()
  }
  if(returnFocus)shortcuts[w.dataset.name]?.focus({preventScroll:true})
}
function openTool(name){
  const existing=[...desk.querySelectorAll('.window')].find(w=>w.dataset.name===name)
  if(existing){
    if(existing.hidden)existing.restoreMinimized()
    else if(name==='Server Control'&&(sim.pending||sim.shutdown))bringTool(name)
    else closeTool(existing)
    return
  }
  if(Object.hasOwn(tools,name))window.eccDiagnostic?.('CONTEXT','Desktop','Opened '+name)
  updateToolShortcut({dataset:{name}},'open')
  if(name==='Server Control'){
    control.hidden=false
    control.classList.add('window')
    fit(control)
    control.dispatchEvent(new PointerEvent('pointerdown',{bubbles:true}))
    return
  }
  const w=document.createElement('section')
  w.className='window'
  w.dataset.name=name
  w.setAttribute('aria-label',name)
  const offset=desk.querySelectorAll('.window').length*18
  const wide=editorNames.includes(name)||name===sim.special||commandApps[name]||['Performance','Server Commands','Log Explorer','Hytale Mods','SPT Mods','Minecraft Mods'].includes(name)
  window.eccCustomize.ensureLayout()
  const startX=$('#shortcuts').offsetLeft+$('#shortcuts').offsetWidth+8
  const endX=control.hidden?desk.clientWidth-8:control.offsetLeft-10
  const room=endX-startX
  const width=Math.min(wide?766:644,desk.clientWidth-16,room>=590?room:Infinity)
  const height=Math.min(wide?548:464,desk.clientHeight-16)
  w.style.width=width+'px'
  w.style.height=height+'px'
  w.style.left=Math.max(8,Math.min(desk.clientWidth-width-8,room>=590?startX:desk.clientWidth*.16+offset))+'px'
  w.style.top=Math.max(8,Math.min(offset,desk.clientHeight-height-8))+'px'
  w.innerHTML='<div class="winhead">'+ico(tools[name])+name+'<i></i><button data-tip="Maximize or restore">'+ico('maximize')+'</button><button data-tip="Close">'+ico('close')+'</button></div><div class="content"></div>'
  desk.append(w)
  const head=w.firstChild, body=w.lastChild
  head.lastChild.onclick=()=>closeTool(w)
  manageWindow(w,head)
  const p=sim
  const log=(message,level='INFO')=>record(message,level,p.name)
  const refresh=()=>{if(sim===p){display();updateChat()}}
  body.addEventListener('open-app',e=>{if(p===sim)bringTool(e.detail)})
  body.addEventListener('updated',refresh)
  body.addEventListener('installed',()=>{refresh();notifyState(p)})
  if(window.eccLan?.openTool?.(body,p,name))return
  if(editorNames.includes(name))renderEditor(body,name,p,log,refresh)
  else if(name==='Log Explorer'){
    logExplorer(body,p)
  }else if(name==='Performance'){
    window.eccPerformance.openProfile(body,p)
  }else renderGameTool(body,name,p,log)
}
document.onkeydown=e=>{
  if(desk.hidden||e.key!=='Escape'||$('dialog[open],.spawnMenu:popover-open')||e.defaultPrevented)return
  const top=[...desk.querySelectorAll('.window:not([hidden])')].sort((a,b)=>b.style.zIndex-a.style.zIndex)[0]
  if(top)closeTool(top)
}
function openLocation(){
  const [id,app]=location.hash.slice(1).split('/')
  const next=profiles.find(p=>p.id===id)
  if(!next){showDashboard();return}
  switchDesktop(next)
  const title=app==='special'?sim.special:Object.keys(tools).find(key=>key.toLowerCase().replaceAll(' ','-')===app)
  if(title)bringTool(title)
}
const updateOverview=buildDashboard()
// Only inherit game metadata. Each server owns its editor, tool state and chat.
window.registerPreviewProfile=function(d,restoring=false){
  const base=gameTemplates.find(p=>p.id===d.id)
  if(!base&&d.id!=='custom')throw Error('Choose a supported game or Custom.')
  const allowed=restoring?/^[A-Z0-9_-]{1,32}$/:/^[A-Z0-9]{1,12}$/
  if(typeof d.prefix!=='string'||!allowed.test(d.prefix)||profiles.some(p=>p.prefix===d.prefix))throw Error('Choose a unique uppercase profile prefix.')
  const gameName=base?.name??'Custom'
  const p={
    id:d.id,gameName,name:gameName+' ['+d.prefix+']',prefix:d.prefix,profile:d.profile,
    capacity:d.capacity,auto:d.auto,special:base?.special,setup:{...d},
    players:nativeProfiles?null:0,online:false,started:0,save:0,restart:0,pid:nativeProfiles?0:48216+profiles.length*21,
    cpu:nativeProfiles?null:5,ram:nativeProfiles?null:base?.ram??1,windows:[],history:null
  }
  if(!window.eccLan)window.initializePreviewEditor(p)
  profiles.push(p)
  addProfileNav(p)
  destinations.set(...serverDestination(p))
  if(restoring)return p
  if(nativeProfiles)pollServers()
  record((nativeProfiles?'Profile saved':'Preview profile created')+' · '+p.profile,'INFO',p.name)
  record('Added '+p.name+' · '+p.profile,'INFO','Program')
  showDashboard()
  $('#fleet').lastElementChild.scrollIntoView({block:'nearest'})
  return p
}
function showDashboard(){
  const began=performance.now()
  leaveSection()
  window.eccDiagnostic?.('CONTEXT','Desktop','Opened dashboard')
  desk.hidden=true
  dashboard.hidden=false
  sim.nav?.classList.remove('current')
  sim.nav?.removeAttribute('aria-current')
  home.classList.add('current')
  home.setAttribute('aria-current','page')
  revealSelection.observe(home)
  showLogs('Program')
  display(true)
  measureNavigation(began,'dashboard')
}
if(!nativeProfiles)record('Server overview ready · '+profiles.length+' profiles · '+profiles.filter(p=>p.online).length+' running.','INFO','Program')
openLocation()
window.addEventListener('hashchange',openLocation)
setInterval(()=>{
  if(document.hidden)return
  if(nativeProfiles){if(!pollServers())display();return}
  const now=Date.now()
  for(const p of profiles){
    if(p.online&&p.auto&&now>=p.restart)lifecycle('Restart',p)
    if(p.online&&now>=p.save){record('World saved','INFO',p.name);p.save=now+(p.editor?.s.save??5)*60000}
  }
  for(const p of profiles)if(p.online)p.cpu=Math.max(1,Math.min(100,p.cpu+Math.round(random()*4-2)))
  const playerCount=profiles.reduce((n,p)=>n+(p.online?p.players:0),0)
  series.forEach((a,i)=>{a.shift();a.push(i>=6&&!sim.online?0:i===5?Math.min(90,playerCount*3):i===6?sim.cpu*2:Math.min(85,Math.max(12,a.at(-1)+(random()-.5)*(i===7?6:31))))})
  outboundSeries.shift()
  outboundSeries.push(Math.max(0,Math.min(85,outboundSeries.at(-1)+(random()-.5)*12)))
  display()
},nativeProfiles?500:1000)
window.eccSmoke=()=>{
  const landing=!dashboard.hidden&&desk.hidden&&channel==='Program'&&$('#fleet').children.length===profiles.length&&
    $('nav [aria-current]')===home&&document.querySelectorAll('nav [aria-current]').length===1
  if(!landing)throw Error('Preview must open on Dashboard')
  $('#stopAll').click()
  if(!dialog.open||!$('dialog p').textContent.includes('24 simulated players'))throw Error('Bulk confirmation missing')
  dialog.close('cancel')
  const online=profiles.map(p=>p.online)
  profiles.forEach(p=>p.online=false)
  display()
  const empty=$('#stopAll').disabled&&!$('#startAll').disabled&&!$('.ovTimeline button')&&$('#playerTotal').textContent==='0 players'
  profiles.forEach((p,i)=>p.online=online[i])
  display()
  if(!empty||!$('.ovTimeline button'))throw Error('Fleet did not recover from all stopped')
  $('#fleet .more').click()
  Array.from($('#serverActions').querySelectorAll('button')).find(b=>b.textContent==='Config Editor').click()
  const editor=desk.querySelector('[data-name="Config Editor"]')
  if(!editor||!dashboard.hidden||home.hasAttribute('aria-current'))throw Error('Dashboard menu routing failed')
  home.click()
  $('#fleet td button').click()
  if(!editor.isConnected||desk.hidden||channel!=='Minecraft')throw Error('Workspace lost after dashboard navigation')
  closeTool(editor)
  home.click()
  const desktops={}
  let tabs=0,documents=0
  for(const p of profiles){
    p.nav.click()
    const apps=[]
    for(const name of Object.keys(tools)){
      if(name==='Server Control')continue
      shortcuts[name].click()
      const w=[...desk.querySelectorAll('.window')].find(w=>w.dataset.name===name)
      if(name==='Server Manager'||name==='Profile Editor'){
        const pages=Array.from(w.querySelectorAll('[data-action^="page:"]'),b=>b.dataset.action)
        for(const page of pages){
          w.querySelector('[data-action="'+page+'"]').click()
          tabs++
        }
      }
      if(name==='Config Editor'){
        for(const index of [1,0]){
          const picker=w.querySelector('.edbar select')
          picker.selectedIndex=index
          picker.dispatchEvent(new Event('change'))
          w.querySelector('[data-action="fields"]').click()
          w.querySelector('[data-action="raw"]').click()
          if(w.querySelector('textarea'))documents++
        }
      }
      if(w?.lastElementChild.childElementCount&&w.offsetWidth>200)apps.push(name)
      w?.querySelector('.winhead button:last-child').click()
    }
    desktops[p.id]=apps.length+1
    if(apps.length!==Object.keys(tools).length-1||!apps.includes(p.special)||channel!==(p.online?p.name:'Program')||!control.offsetWidth||
      $('#gameTitle').textContent!==p.name||!$('#wallpaper').firstElementChild)throw Error('Incomplete desktop '+p.name+' '+apps.join(','))
  }
  profiles[0].nav.click()
  shortcuts['Log Explorer'].click()
  $('#searchLogs').value='draft search'
  profiles[1].nav.click()
  const isolated=!$('#searchLogs')&&sim.id==='pz'
  profiles[0].nav.click()
  if(!isolated||$('#searchLogs').value!=='draft search')throw Error('Workspace isolation failed')
  shortcuts['Log Explorer'].click()
  const press=label=>{
    const b=Array.from(desk.querySelectorAll('.gt button')).find(el=>el.textContent.trim()===label)
    if(!b||b.disabled)throw Error('Missing tool action '+label)
    b.click()
  }
  for(const p of profiles){
    switchDesktop(p)
    if(p.id==='pz'){
      for(const app of ['Item Spawner','Vehicle Spawner','Modded Spawner']){
        openTool(app)
        const target=desk.querySelector('.gt select[aria-label="Online player"]')
        if(!target || target.options.length<2)throw Error('Missing player choices')
        target.selectedIndex=1
        target.dispatchEvent(new Event('change'))
        press('Insert command')
        if(!p.tools[app].draft.includes(target.value))throw Error('Missing recipient')
        openTool(app)
      }
    }else if(p.id==='hy'){
      $('#start').click()
      for(const label of ['Download downloader','Start downloader','Open simulated authorization','Approve'])press(label)
      if(!p.downloaded||p.online)throw Error('Downloader must not start the server')
      $('#start').click()
      if(!$('#device').open||!$('#device output').textContent.startsWith('SRV-'))throw Error('Server authorization missing')
      $('#device').close('cancel')
      openTool(p.special)
      p.downloaded=false
      delete p.tools[p.special]
    }else if(p.id==='spt'){
      openTool(p.special)
      press('Auto-detect')
      press('Start client')
      if(!p.tools[p.special].clients.length)throw Error('Fika launch failed')
      press('Sessions')
      press('Stop client')
      openTool(p.special)
    }else if(p.id==='pw'||p.id==='mc'){
      openTool(p.special)
      press('Review in Server Manager')
      if(!p.editor.drafts['Server Manager'].args)throw Error('Missing launch draft')
      desk.querySelector('[data-name="Server Manager"] [data-action="save"]').click()
      if(p.editor.drafts['Server Manager'].args)throw Error('Launch draft failed validation')
      openTool('Server Manager')
      openTool(p.special)
    }
  }
  profiles[0].nav.click()
  const checks=[]
  shortcuts['Server Control'].click()
  const hidden=control.hidden
  for(const label of Object.keys(tools)){
    shortcuts[label].click()
    const w=[...desk.querySelectorAll('.window')].find(el=>el.dataset.name===label)
    if(w?.dataset.name===label&&w.offsetWidth>200)checks.push(label)
    if(w!==control)w?.querySelector('.winhead button:last-child').click()
  }
  $('#collapse').click()
  const minimized=feed.clientHeight===0
  $('#collapse').click()
  $('#stop').click()
  const confirmed=dialog.open
  dialog.close('cancel')
  showLogs('Program')
  const filtered=feed.children.length>0&&[...feed.querySelectorAll('.entry')].every(row=>row.querySelector('em').textContent==='Program')
  const baseline=logs.length
  for(const key of ['Program','All']){
    showLogs(key)
    if(!composer.hidden||!message.disabled)throw Error('Read-only channel exposed chat')
    composer.requestSubmit()
  }
  if(logs.length!==baseline)throw Error('Unexpected chat delivery')
  const type=text=>{message.value=text;message.dispatchEvent(new Event('input'))}
  showLogs('Minecraft')
  type('private draft')
  for(const key of destinations.keys()){
    if(!logTabs.has(key)){
      if(destinations.get(key).p?.online!==false)throw Error('Missing online channel')
      continue
    }
    logTabs.get(key).click()
    if(message.value!==(key==='Minecraft'?'private draft':''))throw Error('Draft isolation failed')
    if(message.disabled){
      if(key!=='Hytale')throw Error('Unexpected offline destination')
      continue
    }
    type('  ')
    if(!$('#send').disabled)throw Error('Blank chat accepted')
    type('/say <test>')
    $('#send').click()
    if(message.value||logs.at(-1).source!==key||logLines.lastElementChild.lastElementChild.querySelector('span').textContent!=='[ECC] /say <test>')throw Error('Wrong recipient or unsafe chat rendering')
  }
  const routes=logs.length-baseline
  logs.splice(baseline)
  showLogs('Minecraft')
  shortcuts['Log Explorer'].click()
  $('.lxTabs [data-category="Chat"]').click()
  filterLogs()
  const chat=$('.results').innerText.includes('diamonds')&&!$('.results').innerText.includes('World saved')
  shortcuts['Performance'].click()
  const multi=desk.querySelectorAll('.window').length===3
  snapWindow(control,'lt')
  const corner=control.offsetWidth<desk.clientWidth*.52&&control.offsetHeight<desk.clientHeight*.52
  const grid=$('.tile-picker button[aria-label="Grid"]')
  grid?.click()
  const panes=[...desk.querySelectorAll('.window')].map(w=>({x:w.offsetLeft,y:w.offsetTop,w:w.offsetWidth,h:w.offsetHeight}))
  const tiled=!!grid&&corner&&panes.every((p,i)=>p.w>0&&p.h>0&&p.x+p.w<=desk.clientWidth&&p.y+p.h<=desk.clientHeight&&
    panes.slice(i+1).every(q=>p.x+p.w<=q.x||q.x+q.w<=p.x||p.y+p.h<=q.y||q.y+q.h<=p.y))
  restoreDesktopWindow(control)
  shortcuts['Performance'].click()
  shortcuts['Log Explorer'].click()
  $('#disk-picker').click()
  $('#disk-menu').lastElementChild.click()
  const disk=$('#disk-picker').textContent.includes('E:')
  $('#disk-menu').firstElementChild.click()
  $('#agent-picker').click()
  const agents=!$('#agent-menu').hidden&&$('#agent-menu').children.length===6
  $('#agent-picker').click()
  document.activeElement.blur()
  const prior={...sim},count=logs.length
  type('held draft')
  lifecycle('Stop')
  const stopped=!$('#start').disabled&&$('#stop').disabled&&message.disabled&&$('#send').disabled&&channel==='Program'&&!logTabs.has(sim.name)
  $('#start').click()
  const started=$('#start').disabled&&!$('#stop').disabled&&sim.pid!==prior.pid&&message.value==='held draft'&&!message.disabled
  type('')
  message.blur()
  Object.assign(sim,prior)
  logs.splice(count)
  display()
  home.click()
  if(!desk.hidden||dashboard.hidden||channel!=='Program')throw Error('Dashboard return failed')
  return {desktops,tabs,documents,isolated,routes,hidden,minimized,tiled,disk,agents,passed:tabs===128&&documents===16&&routes===destinations.size-1&&tiled&&disk&&agents&&hidden&&minimized&&checks.length===Object.keys(tools).length&&confirmed&&filtered&&chat&&multi&&started&&stopped&&feed.clientHeight>100,checks,confirmed,filtered,chat,multi,started,stopped,logHeight:feed.clientHeight,controlOverflow:$('#readings').scrollHeight-$('#readings').clientHeight}
}

;globalThis.eccScriptTrace?.('finish','desktop.js');
