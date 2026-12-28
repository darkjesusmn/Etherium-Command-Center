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
  async function estimate(targets){
    const start=performance.now()
    log('DEBUG','Requesting a seven-day launch estimate for '+targets.length+' profiles.')
    try{
      const rows=targets.map(p=>({prefix:p.prefix,revision:p.setup?.revision}))
      const remote=window.eccLan?.performanceRead
      if(!rows.length||!remote&&rows.some(r=>!r.revision))throw Error()
      const result=remote?await remote('Capacity',{targets:rows.map(({prefix})=>({prefix}))}):await window.planningRequest('Capacity',{targets:rows})
      if(!result?.headline)throw Error()
      log('CONTEXT',result.warning?'Resource pressure is likely. The operator controls launch.':
        result.confidence==='Insufficient'?'Insufficient evidence to project the full launch.':'Compared profile peaks with current host load.')
      return result
    }catch{
      log('CONTEXT','ECC could not estimate launch capacity. The estimate is unavailable and no server was started.');log('ERROR','Capacity check unavailable. Refresh Performance and check profile revisions.')
      return {confidence:'Insufficient',headline:'Estimate unavailable',detail:'Check host metrics and saved profiles before launching.'}
    }finally{log('PERF','Capacity estimate round trip',start)}
  }
  function mount(root,profiles){
    const row=add(root,'div','p12-row')
    const pick=add(row,'select')
    pick.setAttribute('aria-label','Launch profile')
    const choices=profiles.filter(p=>!p.online&&!p.pending&&!p.shutdown&&!p.unknown&&!p.launcherPending)
    if(choices.length>1&&choices.length<=32)pick.add(new Option('All stopped profiles','*'))
    for(const p of choices)pick.add(new Option(p.profile+' ['+p.prefix+']',p.prefix))
    if(choices.length)pick.value=choices[0].prefix
    add(row,'small','','Last seven days · Current profile revision')
    const refresh=add(row,'button','push','Refresh')
    const status=add(root,'div','p12-box')
    status.setAttribute('role','status')
    const split=add(root,'div','p12-split')
    let ticket=0
    async function draw(){
      const id=++ticket
      const targets=choices.filter(p=>pick.value==='*'||p.prefix===pick.value)
      status.replaceChildren()
      split.replaceChildren()
      if(!targets.length||targets.some(p=>!profiles.includes(p)||p.online||p.pending||p.shutdown||p.unknown||p.launcherPending)){
        status.textContent=choices.length?'Server status changed. Reopen Resource planning.':'No stopped profiles available to estimate.'
        return
      }
      status.textContent='Checking observed peaks and current host load…'
      const data=await estimate(targets)
      if(id!==ticket||!root.isConnected)return
      status.replaceChildren()
      if(targets.some(p=>p.online||p.pending)){status.textContent='Server status changed. Refresh before launching.';return}
      add(status,'h3',data.warning?'warn':data.host?'good':'',data.headline)
      add(status,'p','',data.detail)
      const load=add(split,'section','p12-box')
      add(load,'h3','','Projected host load')
      if(data.host){
        bar(load,'Memory',data.host.ram,data.ram,data.host.ramTotal,' GiB')
        bar(load,'CPU',data.host.cpu,data.cpu,100,'%')
        const legend=add(load,'p','p12-row')
        add(legend,'strong','','■ Current usage')
        add(legend,'b','accent','■ Estimated addition')
        add(load,'small','','Warnings appear below 10% or 1 GiB free memory, or at 90% CPU demand.')
      }else add(load,'p','','Missing readings stay unknown. ECC will still let you review and start eligible servers.')
      const info=add(split,'section','p12-box')
      add(info,'h3','','Estimate confidence')
      entry(info,'Recent activity',targets.length+' selected'+(Number.isFinite(data.hours)?' · '+data.hours+' observed hourly intervals'+(targets.length>1?' (minimum)':''):''),data.confidence)
      if(data.host)entry(info,'Paired readings','CPU and RAM together',String(data.samples))
      add(info,'p','','ECC adds each selected profile’s observed peak CPU and RAM to current usage. Peaks may occur at different times. New players or mods can raise demand.')
      if(data.lastMs)add(info,'small','','Oldest last reading · '+new Date(data.lastMs).toLocaleString())
    }
    refresh.onclick=pick.onchange=draw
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
      if(data.host)add(box,'small','',data.confidence+' confidence · Observed peaks over seven days')
    })
  }
  return {mount,advise}
})()
;globalThis.eccScriptTrace?.('finish','planning.js')
