'use strict'
;globalThis.eccScriptTrace?.('start','planning.js')
window.eccPlanning=(()=>{
  const log=(level,message,start)=>window.eccDiagnostic?.(level,'Resource planning',message,start==null?undefined:performance.now()-start)
  function add(parent,tag,cls,value){
    const n=document.createElement(tag)
    if(cls)n.className=cls
    if(value!=null)n.textContent=value
    parent.append(n)
    return n
  }
  function entry(box,title,subtitle,value){
    const row=add(box,'div','p12-entry')
    add(add(row,'b','',title),'small','',subtitle)
    add(row,'strong','',value)
  }
  function bar(box,name,used,added,total,unit){
    const fmt=n=>String(+n.toFixed(1))+unit
    entry(box,name,fmt(used)+' in use + '+fmt(added)+' estimated',fmt(used+added)+' / '+fmt(total))
    const track=add(box,'div','p12-bar')
    track.setAttribute('aria-hidden','true')
    for(const amount of [used,added]){
      const fill=add(track,'i')
      fill.style.flexShrink='0'
      fill.style.width=Math.min(100,amount*100/total)+'%'
    }
  }
  const pending=new Map()
  const drive=p=>/^([a-z]:)[\\/]/i.exec(p.setup?.directory)?.[1].toUpperCase()
  const stopped=p=>!p.online&&!p.pending&&!p.shutdown&&!p.unknown&&!p.launcherPending&&!p.stopTicket&&
    p.checked===true&&Number.isFinite(p.observedAt)&&Date.now()-p.observedAt>=0&&Date.now()-p.observedAt<6000&&
    (typeof serverStatusError==='undefined'||!serverStatusError)
  const amount=(v,unit)=>Number.isFinite(v)&&v>=0?String(+v.toFixed(1))+unit:'Unknown'
  const describeHealth=p=>{
    const result=window.eccProfilesLibrary?.health?.(p)
    const verdict={ready:'Config ready',optional:'Optional feature unavailable',blocked:'Config blocked',pending:'Setup pending',mismatch:'Config mismatch',checking:'Checking configuration'}[result?.severity]
    return verdict||'Config unverified'
  }
  async function estimate(targets){
    const start=performance.now(),remote=window.eccLan?.performanceRead
    const original=targets.map(p=>p.setup?.revision)
    const rows=targets.map((p,i)=>{
      const row={prefix:p.prefix}
      if(!remote){
        row.revision=original[i]
        const letter=drive(p)
        if(letter)row.drive=letter
      }
      return row
    })
    const key=JSON.stringify([!!remote,rows,original])
    log('DEBUG','Requesting a seven-day launch estimate for '+targets.length+' profiles.')
    try{
      if(window.eccLan&&!remote||!rows.length||rows.length>32||!remote&&rows.some(r=>!r.revision)||!targets.every(stopped))throw Error()
      let task=pending.get(key)
      if(!task){
        const request=remote||window.planningRequest
        task=Promise.resolve(request('Capacity',{targets:rows})).finally(()=>pending.delete(key))
        pending.set(key,task)
      }
      const result=await task
      if(!result?.headline)throw Error()
      if(remote!==window.eccLan?.performanceRead||targets.some((p,i)=>!stopped(p)||rows[i].prefix!==p.prefix||
         original[i]!==p.setup?.revision||!remote&&rows[i].drive!==drive(p))){
        log('CONTEXT','A selected profile changed during the estimate.')
        return {confidence:'Insufficient',headline:'Selection changed',detail:'Review the saved profiles and refresh.'}
      }
      log('CONTEXT',result.warning?'Resource pressure is likely. The operator controls launch.':
        result.confidence==='Insufficient'?'Insufficient evidence to project the full launch.':'Compared profile peaks with current host load.')
      return result
    }catch{
      log('CONTEXT','ECC could not estimate launch capacity. The estimate is unavailable and no server was started.')
      log('ERROR','Capacity check unavailable. Refresh Performance and check profile revisions.')
      return {confidence:'Insufficient',headline:'Estimate unavailable',detail:'Check host metrics and saved profiles before launching.'}
    }finally{log('PERF','Capacity estimate round trip',start)}
  }
  function showEvidence(root,targets,rows){
    if(!Array.isArray(rows))return
    const box=add(root,'section','p12-box p12-evidence')
    add(box,'h3','','Selected profiles')
    const volumes=new Map()
    for(const p of targets){
      const data=rows.find(r=>r.prefix===p.prefix)
      if(!data)continue
      const pairs=data.pairedSamples
      const notes=[pairs+' paired readings',data.pairedHours+' observed hours',describeHealth(p)]
      if(data.gapHours)notes.push(data.gapHours+' hours with gaps')
      if(data.lastMs)notes.push('Latest pair · '+new Date(data.lastMs).toLocaleString())
      if(data.stale&&data.lastMs)notes.push('Over 24 hours old')
      if(!data.sufficient)notes.push('Needs at least 10 paired readings')
      const peaks='Peak '+amount(data.cpu,'% CPU')+' · '+amount(data.ram,' GiB RAM')
      entry(box,p.profile+' ['+p.prefix+']',notes.join(' · '),data.sufficient?peaks:'Estimate unavailable')
      const letter=window.eccLan?null:drive(p)
      const key=letter||p
      if(!volumes.has(key))volumes.set(key,{letter,names:[],data})
      volumes.get(key).names.push(p.prefix)
    }
    for(const {letter,names,data} of volumes.values()){
      const total=Number.isFinite(data.totalGiB)&&data.totalGiB>0?data.totalGiB:null
      const free=Number.isFinite(data.freeGiB)&&data.freeGiB>=0&&(!total||data.freeGiB<=total)?data.freeGiB:null
      entry(box,'Game drive '+(letter||'')+' · '+names.join(', '),
        (names.length>1?'Shared space. ':window.eccLan?'Space can be shared across profiles. ':'')+
        'Growth after launch unknown.'+(data.diskMs?' Checked '+new Date(data.diskMs).toLocaleTimeString():''),
        free===null?'Free space unavailable':amount(free,' GiB')+(total?' of '+amount(total,' GiB'):'')+' free')
    }
  }
  function mount(root,profiles,keep){
    const row=add(root,'div','p12-row')
    const pick=add(row,'select')
    pick.setAttribute('aria-label','Launch profile')
    const choices=profiles.filter(stopped)
    if(choices.length>1){
      if(choices.length<=32)pick.add(new Option('All stopped profiles','*'))
      pick.add(new Option('Choose profiles','+'))
    }
    for(const p of choices)pick.add(new Option(p.profile+' ['+p.prefix+']',p.prefix))
    if(choices.length){
      const retained=choices.find(p=>keep?.selected.includes(p))
      pick.value=(retained||choices[0]).prefix
      if(keep?.mode==='*'&&choices.length>1&&choices.length<=32)pick.value='*'
      if(keep?.mode==='+'&&choices.length>1)pick.value='+'
    }
    add(row,'small','','Last seven days · Current profile revision')
    const refresh=add(row,'button','push','Refresh')
    const group=add(root,'div','p12-row p12-pick')
    group.setAttribute('role','group')
    group.setAttribute('aria-label','Planned simultaneous starts')
    const inputs=choices.map(p=>{
      const label=add(group,'label')
      const input=add(label,'input')
      input.type='checkbox'
      input.checked=keep?keep.selected.includes(p):p===choices[0]
      label.append(p.profile+' ['+p.prefix+']')
      input.onchange=draw
      return input
    })
    const status=add(root,'div','p12-box')
    status.setAttribute('role','status')
    const split=add(root,'div','p12-split')
    const evidence=add(root,'div')
    let ticket=0
    async function draw(){
      const id=++ticket
      group.hidden=pick.value!=='+'
      const targets=choices.filter((p,i)=>group.hidden?pick.value==='*'||p.prefix===pick.value:inputs[i].checked)
      status.replaceChildren()
      split.replaceChildren()
      evidence.replaceChildren()
      if(!targets.length||targets.length>32){
        status.textContent=choices.length?'Select between 1 and 32 stopped profiles.':'No stopped profiles available to estimate.'
        return
      }
      if(targets.some(p=>!profiles.includes(p)||!stopped(p))){
        status.textContent='Server status changed. Reopen Resource planning.'
        return
      }
      status.textContent='Checking observed peaks and current host load…'
      const data=await estimate(targets)
      if(id!==ticket||!root.isConnected)return
      status.replaceChildren()
      if(targets.some(p=>!profiles.includes(p)||!stopped(p))){status.textContent='Server status changed. Refresh before launching.';return}
      const projected=data.host&&[data.host.ram,data.host.cpu,data.ram,data.cpu].every(n=>Number.isFinite(n)&&n>=0)&&data.host.ramTotal>0
      add(status,'h3',data.warning?'warn':projected?'good':'',data.headline)
      add(status,'p','',data.detail)
      const load=add(split,'section','p12-box')
      add(load,'h3','','Projected host load')
      if(projected){
        bar(load,'Memory',data.host.ram,data.ram,data.host.ramTotal,' GiB')
        bar(load,'CPU',data.host.cpu,data.cpu,100,'%')
        const legend=add(load,'p','p12-row')
        add(legend,'strong','','■ Current usage')
        add(legend,'b','accent','■ Estimated addition')
        add(load,'small','','Warnings appear below 10% or 1 GiB free memory, at 90% CPU demand, or when a selected game drive is full.')
      }else{
        if(data.host)add(load,'p','','Current host · '+amount(data.host.cpu,'% CPU')+' · '+amount(data.host.ram,' GiB RAM in use')+' of '+amount(data.host.ramTotal,' GiB'))
        add(load,'p','','Missing readings stay unknown. No combined estimate is available.')
      }
      if(data.host?.time)add(load,'small','','Host snapshot · '+new Date(data.host.time).toLocaleTimeString()+' · Refresh before launching.')
      const info=add(split,'section','p12-box')
      add(info,'h3','','Estimate confidence')
      entry(info,'Recent activity',targets.length+' selected'+(Number.isFinite(data.hours)?' · '+data.hours+' observed hourly intervals'+(targets.length>1?' (minimum)':''):''),data.confidence)
      if(Number.isFinite(data.samples))entry(info,'Paired readings','CPU and RAM together',String(data.samples))
      add(info,'p','','ECC adds each selected profile’s observed peak CPU and RAM to current usage. Peaks may occur at different times. New players or mods can raise demand.')
      if(data.lastMs)add(info,'small','','Oldest last reading · '+new Date(data.lastMs).toLocaleString())
      showEvidence(evidence,targets,data.profiles)
    }
    pick.onchange=draw
    refresh.onclick=()=>{
      const current=profiles.filter(stopped)
      if(current.length===choices.length&&current.every((p,i)=>p===choices[i]))return draw()
      ticket++
      const selected=choices.filter((p,i)=>pick.value==='+'?inputs[i].checked:pick.value===p.prefix)
      root.replaceChildren()
      mount(root,profiles,{selected,mode:pick.value})
    }
    draw()
  }
  function advise(dialog,confirm,targets){
    if(!window.planningRequest)return
    const box=document.createElement('div')
    box.className='p12-advice'
    box.setAttribute('role','status')
    box.textContent='Checking capacity…'
    dialog.querySelector('form').before(box)
    confirm.disabled=true
    let active=true
    function release(){
      if(!active)return
      active=false
      clearTimeout(timeout)
      confirm.disabled=false
    }
    // Leave Cancel available throughout. A missing reading never locks Start.
    const timeout=setTimeout(()=>{
      release()
      box.textContent='Capacity check delayed. Review host usage before launching.'
      log('CONTEXT','Launch remains available without a timely estimate.')
    },1500)
    dialog.addEventListener('close',()=>{release();box.remove()},{once:true})
    estimate(targets).then(data=>{
      if(!active||!dialog.open)return
      release()
      box.replaceChildren()
      box.classList.toggle('warn',!!data.warning)
      add(box,'strong','',data.headline)
      add(box,'small','',data.detail)
      if(data.host&&data.confidence!=='Insufficient')add(box,'small','',data.confidence+' confidence · Observed peaks over seven days')
    })
  }
  return {mount,advise}
})()
;globalThis.eccScriptTrace?.('finish','planning.js')
