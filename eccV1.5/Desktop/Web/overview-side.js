'use strict'
;globalThis.eccScriptTrace?.('start','overview-side.js');

// The shell supplies the clock and profiles. No second telemetry or event timer.
function buildOverviewSide(element,profiles,openProfile){
  element.classList.add('overviewSide')
  element.innerHTML=`
    <section class="ovAttention" aria-label="Needs attention">
      <h2><svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round" stroke-linecap="round" aria-hidden="true">
        <path d="M12 2L1 21h22ZM12 9v5m0 3v.2"/>
      </svg>Needs attention</h2>
      <div class="ovIssues"></div>
    </section>
    <section class="ovUpcoming" aria-label="Upcoming events">
      <h2>${ico('clock')}Upcoming events</h2>
      <div class="ovTimeline"></div>
    </section>`
  const issues=element.querySelector('.ovIssues')
  const heading=issues.parentElement.querySelector('h2')
  const warningHeading=heading.innerHTML
  const timeline=element.querySelector('.ovTimeline')
  let lastIssues, lastSchedule, visible=[], timelineTop=0
  timeline.addEventListener('scroll',()=>{timelineTop=timeline.scrollTop},{passive:true})
  function showIssues(){
    const started=performance.now()
    const missing=profiles.filter(p=>nativeProfiles?!!p.serverError:p.id==='hy'&&!p.downloaded&&!p.online)
    const profileWarning=document.getElementById('profileStatus')?.classList.contains('profile-warning')
    const key=JSON.stringify([serverStatusError,profileWarning,missing.map(p=>[p.prefix,p.profile,p.serverError])])
    if(lastIssues===key)return
    // Only report availability transitions. Profile names and raw errors stay out.
    const unavailable=!!serverStatusError
    if(showIssues.unavailable!==unavailable && typeof globalThis.eccDiagnostic==='function'){
      showIssues.unavailable=unavailable
      const elapsed=performance.now()-started
      try{
        eccDiagnostic('DEBUG','Dashboard','Checked server status for dashboard warnings.')
        eccDiagnostic('CONTEXT','Dashboard',unavailable?'Status is unavailable. The dashboard cannot confirm which servers are online.':'The status check returned without a server status error.')
        if(unavailable)eccDiagnostic('ERROR','Dashboard','Status lookup failed. Check Server Control and the latest worker entry in Journal before starting a server.')
        eccDiagnostic('PERF','Dashboard','Time to compare dashboard warnings.',elapsed)
      }catch{}
    }
    lastIssues=key
    issues.replaceChildren()
    issues.parentElement.classList.toggle('ovClear',!missing.length&&!serverStatusError&&!profileWarning)
    if(!missing.length&&!serverStatusError&&!profileWarning){
      heading.innerHTML=ico('check')+'All clear'
      issues.textContent='No active warnings.'
      return
    }
    heading.innerHTML=warningHeading
    if(serverStatusError)issues.textContent='Server status unavailable. '+serverStatusError
    if(profileWarning)issues.append(' Profile files need attention. Choose Review files in Server overview.')
    for(const p of missing){
      const button=document.createElement('button')
      button.type='button'
      button.innerHTML=icon(p.id)+'<span><b></b><small>Install server files</small></span><span aria-hidden="true">›</span>'
      button.querySelector('b').textContent=(p.gameName??p.name)+' · '+p.prefix
      button.dataset.tip='Open Hytale Manager for '+p.profile
      if(nativeProfiles){
        button.dataset.tip=p.serverError
        button.querySelector('small').textContent=p.serverError
      }
      button.onclick=()=>openProfile(p,nativeProfiles?'Server Control':'Hytale Manager')
      issues.append(button)
    }
  }
  function showEvents(){
    const events=[]
    for(const p of profiles){
      if(!p.online||nativeProfiles)continue
      if(Number.isFinite(p.save))events.push({p,label:'Save',time:p.save})
      if(p.auto&&Number.isFinite(p.restart))events.push({p,label:'Restart',time:p.restart})
    }
    events.sort((a,b)=>a.time-b.time)
    const key=JSON.stringify(events.map(({p,label,time})=>[p.prefix,p.profile,label,time]))
    if(lastSchedule===key)return
    lastSchedule=key
    const previous=timelineTop
    const focus=timeline.contains(document.activeElement)?document.activeElement.dataset.event:null
    const fragment=document.createDocumentFragment()
    visible=events.map(({p,label,time})=>{
      const row=document.createElement('button')
      row.type='button'
      row.dataset.event=p.prefix+'-'+label
      row.className=label==='Save'?'ovSave':'ovRestart'
      row.innerHTML='<span>'+ico(label==='Save'?'save':'refresh')+'</span><span><b></b><small><time></time><span></span></small></span>'
      row.querySelector('b').textContent=label+' · '+p.name
      const clock=new Date(time).toTimeString().slice(0,8)
      row.querySelector('small span').textContent=clock
      row.dataset.tip=p.profile+' ['+p.prefix+'] · '+label+' at '+clock+' · Open Server Control'
      row.onclick=()=>openProfile(p,'Server Control')
      fragment.append(row)
      return {row,time,clock:row.querySelector('time')}
    })
    timeline.replaceChildren(fragment)
    if(!events.length)timeline.textContent='No events scheduled.'
    if(focus)visible.find(item=>item.row.dataset.event===focus)?.row.focus({preventScroll:true})
    if(previous)timeline.scrollTop=previous
  }
  function update(nowMs=Date.now()){
    showIssues()
    showEvents()
    for(const {time,clock} of visible){
      const delta=Math.ceil((time-nowMs)/1000)
      const text=delta>0?'in '+duration(delta):'Due now'
      if(clock.textContent!==text)clock.textContent=text
    }
  }
  update()
  return update
}

;globalThis.eccScriptTrace?.('finish','overview-side.js');
