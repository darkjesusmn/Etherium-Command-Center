'use strict'
;globalThis.eccScriptTrace?.('start','operations.js');
window.eccOperations=(()=>{
  const tabs=['Queue','Manage Schedules','History','Maintenance'],pageSize=50
  const date=new Intl.DateTimeFormat(undefined,{month:'short',day:'numeric',year:'numeric',hour:'2-digit',minute:'2-digit',second:'2-digit',hourCycle:'h23'})
  const log=(level,description,ms)=>window.eccDiagnostic?.(level,'Operations',description,ms)
  const profileLabel=p=>p.profile+' ['+p.prefix+']'
  const cadence=s=>s.repeat==='Interval'?'Every '+s.minutes+' min':s.repeat
  const local=t=>{const d=new Date(t);return new Date(t-d.getTimezoneOffset()*60000).toISOString().slice(0,19)}
  function node(parent,tag,cls,label){
    const n=document.createElement(tag)
    if(cls)n.className=cls
    if(label!=null)n.textContent=label
    parent.append(n)
    return n
  }
  function button(parent,text,fn,cls,glyph){
    const b=node(parent,'button',cls,text)
    b.type='button'
    if(glyph)b.insertAdjacentHTML('afterbegin',ico(glyph))
    b.onclick=fn
    return b
  }
  let root,profiles=[],snapshot,loading,scheduled=false,writing=false,epoch=0,tab=0,page=0,signature
  let filters,filter,search,scroller,table,count,message,create,prev,next,timer,tabsBar
  let running,banner,maintenance
  let lanQueue
  let planBar,planTitle,planDetail,checkingPlan=false
  async function refreshPlan(){
    if(!planBar||checkingPlan||tab===3||!visible())return
    checkingPlan=true
    try{
      const current=await window.planningRequest('List',{})
      if(!visible()||tab===3)return
      planBar.hidden=!current||['Cancelled','Completed','Recovered'].includes(current.status)
      if(planBar.hidden)return
      const review=current.status==='Review',scheduled=current.status==='Scheduled'
      planBar.className=review?'eo-recovery':'eo-recording'
      planTitle.textContent=review?'Maintenance · Review required':'Maintenance · '+current.status
      planDetail.textContent=(current.prefix==='*'?'All reviewed servers':current.prefix)+' · '+
        (review?'Automatic actions paused. Check the last step in Maintenance.':
          scheduled?date.format(current.due):current.completed+' of '+current.total+' steps confirmed · '+current.step)
    }catch{
      if(!visible()||tab===3)return
      planBar.hidden=false
      planBar.className='eo-recovery'
      planTitle.textContent='Maintenance status unavailable'
      planDetail.textContent='Review maintenance storage and the desktop journal before continuing.'
    }finally{checkingPlan=false}
  }
  let recoveryBar,reviewRecovery
  function setRecovery(review){
    reviewRecovery=review
    if(!recoveryBar)return
    recoveryBar.hidden=!review
    paint()
  }
  // Session-only rows. Never retain worker text, paths, codes or device URLs.
  const hyActive=new Map(),hyRecent=[]
  const jobs=new Map(),localHistory=[]
  let sequence=0
  // Only bounded stage counters may cross into Operations. A completed write
  // does not establish loader recognition or Steam acquisition.
  const modActions=new Map([
    ['LocalMods',new Map([
      ['Adopt','Existing entries recorded. Review them in Existing files.'],
      ['Disable','Selection disabled. Verify loading on the next start.'],
      ['Enable','Selection enabled. Verify loading on the next start.'],
      ['Remove','Selection removed. Check Existing files for recovery.'],
      ['Restore','Selection restored. Check its enabled state before starting.']
    ])],
    ['Mod',new Map([
      ['Plan','Preview ready. Check dependencies and any blockers before confirmation.'],
      ['Apply','Changes applied. Review Downloads before starting the affected game or pack.'],
      ['Manage','Managed JAR changed. Check Downloads for recovery and restart to load changes.'],
      ['Restore','Change restored. Restart the affected game to reload files.']
    ])],
    ['SptMod',new Map([
      ['Download','Archive saved to Downloads. Review it before installing.'],
      ['PreviewInstall','Package preview complete. Review the installation targets before confirming.'],
      ['Install','Mod installed. Restart affected processes and verify loading.'],
      ['Enable','Mod enabled for the next start.'],
      ['Disable','Mod disabled for the next start.']
    ])],
    ['PzMod',new Map([
      ['Enable','Enabled in the server INI for the next start.'],
      ['Disable','Disabled in the server INI. Files were kept.'],
      ['Uninstall','Removed from the server INI. Local and Steam cache files were kept.'],
      ['Add','Workshop selection configured in the INI. Steam requests files on the next Steam-enabled start.'],
      ['Import','Local mod import completed. Verify loading at the next start.']
    ])]
  ])
  function trackMod(prefix,operation,action,send,job){
    const success=modActions.get(operation)?.get(action)
    if(!success||!/^[A-Z0-9_-]{1,32}$/i.test(prefix))return send()
    const id='mod-'+(++sequence),start=performance.now()
    const kind=({SptMod:'SPT Mods',PzMod:'Zomboid Mods',Mod:'Mods',LocalMods:'Existing mods'})[operation]+' · '+action
    const repaint=()=>{if(visible()&&tab!==1)paint()}
    let frame=0,lastPaint=-Infinity
    const item={id,prefix,kind,due:Date.now(),enabled:true,repeat:'Once',manager:true,
      message:'Waiting for desktop confirmation.'}
    if((operation==='Mod'&&['Plan','Apply'].includes(action)||operation==='SptMod'&&['Install','PreviewInstall'].includes(action))&&/^[a-f0-9-]{36}$/i.test(job)){
      item.cancelMod=()=>{
        if(!jobs.has(id)||item.cancelling)return
        window.chrome.webview.postMessage({type:'tools.cancel',job})
        item.cancelling=true
        item.message='Cancellation requested'
        repaint()
      }
    }
    jobs.set(id,item)
    log('DEBUG',kind+' requested.')
    repaint()
    return run()
    async function run(){
      let status='Failed',message='Check the mod manager and current files before retrying.'
      try{
        const reply=await send(stage=>{
          if(!item.cancelMod||item.cancelling||typeof stage!=='string'||!/^(Staging bytes|Preparing files|Downloading files) \d{1,12}\/\d{1,12}$/.test(stage)||item.message===stage)return
          item.message=stage
          const now=performance.now()
          if(now-lastPaint>=100){lastPaint=now;repaint()}
          else if(!frame)frame=setTimeout(()=>{frame=0;lastPaint=performance.now();repaint()},100)
        })
        if(reply?.result?.cancelled===true){
          status='Cancelled'
          message='Check Downloads for an interrupted change or restore before retrying.'
        }else if(operation==='Mod'&&action==='Plan'&&reply?.result?.plan?.ok===false){
          status='Review'
          message='Review the preview for unchanged releases or blockers. No files were changed.'
        }else if(reply?.ok===true&&reply.result){
          status='Succeeded'
          message=success
        }
        return reply
      }finally{
        clearTimeout(frame)
        if(status==='Failed'&&(item.cancelMod||operation==='Mod'))message='Check Downloads for recovery and verify current files before retrying.'
        jobs.delete(id)
        localHistory.unshift({id,prefix,kind,status,message:'This session · '+message,time:Date.now(),manager:true})
        if(localHistory.length>100)localHistory.pop()
        if(status==='Failed')log('CONTEXT',kind+' did not return a confirmed result. The queue recorded the failed attempt.');log(status==='Failed'?'ERROR':'CONTEXT',kind+' · '+status+'. '+message)
        log('PERF',kind+' · Time to desktop result',performance.now()-start)
        repaint()
      }
    }
  }
  function lifecycleJob(prefix,kind){
    const id='manual-'+(++sequence)
    let requested=false
    const repaint=()=>{if(visible()&&tab!==1)paint()}
    const item={id,prefix,kind,due:Date.now(),enabled:true,repeat:'Once',manager:true,manual:true,status:'Queued',cancel(){
      if(!jobs.has(id)||requested||item.status==='Running')return
      requested=true
      item.status='Cancel requested'
      log('CONTEXT','Cancellation requested for '+id+'. Checking before dispatch.')
      repaint()
    }}
    jobs.set(id,item)
    repaint()
    return {
      get cancelled(){return requested},
      stage(status){
        if(!jobs.has(id)||requested)return false
        item.status=status
        repaint()
        return true
      },
      finish(status,message){
        if(!jobs.delete(id))return
        // Dispatched actions already have an authoritative worker history.
        if(status)localHistory.unshift({id,prefix,kind,status,message,time:Date.now(),manager:true})
        if(localHistory.length>100)localHistory.pop()
        repaint()
      }
    }
  }
  const hyActions=new Set(['Files','DownloaderAuthStatus','DownloaderVersion','DownloaderCheck','ServerCheck','DownloaderUpdate','DownloaderReauthorize','Conflicts','Toggle','Notes','Add','Delete','Configs','OpenSelected','Folder','ModFolder','SaveDownloader','Search','Link','CheckMods','UpdateMod','ModPage','MoreMods'])
  const hyStage=/^(?:Starting Hytale downloader|Extracting verified package|Installing verified files|Verified files installed|Reading installed mods|Reading Hytale mod metadata|Checking linked mods|Downloading package|Downloader progress|Waiting for approval|Cancellation requested|Checking downloader login|Downloader login confirmed|Checking server version|Checking downloader version)(?: \d{1,16}\/\d{1,16})?$/
  function hytale(prefix,action,status,stage){
    if(!/^[A-Z0-9_-]{1,32}$/i.test(prefix)||!hyActions.has(action))return
    let item=hyActive.get(prefix)
    if(status==='Running'){
      item={id:'hy-'+prefix,prefix,kind:'Hytale · '+action.replace(/([a-z])([A-Z])/g,'$1 $2'),due:Date.now(),enabled:true,repeat:'Once',status,manager:true,message:'Pending'}
      hyActive.set(prefix,item)
    }else if(!item)return
    else if(status==='Progress'){
      if(!hyStage.test(stage)||stage===item.message)return
      item.message=stage
    }else if(['Succeeded','Failed','Interrupted','Completed'].includes(status)){
      hyActive.delete(prefix)
      hyRecent.unshift({...item,status,time:Date.now(),message:'This session · '+(status==='Succeeded'||status==='Completed'?'See Hytale Manager for results.':'Check Hytale Manager and files before retrying.')})
      if(hyRecent.length>50)hyRecent.pop()
    }else return
    if(visible()&&tab!==1)paint()
  }
  function progress(item){
    if(lanQueue)return
    if(!item&&!running&&banner?.hidden)return
    running=item
    if(!banner)return
    banner.hidden=!item
    banner.textContent=item?'Running · '+item.kind+' · '+target(item):''
    if(visible())paint()
  }
  const profile=prefix=>profiles.find(p=>p.prefix===prefix)
  const target=s=>s.update?'ECC desktop':profile(s.prefix)?profileLabel(profile(s.prefix)):s.prefix+' · Missing profile'
  let recordingRow,recordingLabel,rec,describe,recordings=[],lastSession
  function recording(next,format){
    rec=next
    describe=format
    const latest=next.history?.[0]?.sessionId
    if(lastSession!==latest){
      lastSession=latest
      recordings=(next.history||[]).map(h=>({manager:true,update:true,prefix:':desktop',
        id:h.sessionId,kind:'Diagnostic Recording',status:h.outcome,time:Date.parse(h.endedUtc||h.lastWriteUtc||h.startedUtc),
        message:format(h)})).filter(h=>Number.isFinite(h.time))
      if(visible()&&tab===2)paint()
    }
    if(recordingRow&&visible())paintRecording()
  }
  function paintRecording(){
    recordingRow.hidden=!rec||(!rec.enabled&&rec.state!=='Stopping')
    if(recordingRow.hidden)return
    const summary=describe(rec)
    if(recordingLabel.textContent!==summary){
      recordingLabel.textContent=summary
      recordingLabel.dataset.tip=summary
    }
  }
  let updates=[],readingUpdates=false
  async function refreshUpdates(){
    if(readingUpdates||tab!==2||!window.diagnosticsRequest)return
    readingUpdates=true
    try{
      const data=await window.diagnosticsRequest('UpdateStatus')
      updates=(data.transactions||[]).map(t=>({
        update:true,manager:true,prefix:':desktop',kind:'ECC update · '+t.version,
        time:new Date(t.timestamp).getTime(),status:t.outcome,
        message:[t.actor,t.message,t.elapsedMs+' ms'].join(' · ')
      })).filter(t=>Number.isFinite(t.time))
      if(visible()&&tab===2)paint()
    }catch{log('ERROR','Could not refresh ECC update history.')}
    finally{readingUpdates=false}
  }
  const visible=()=>root?.isConnected&&!root.hidden&&!document.hidden
  function report(text,bad=false,transient=false){
    message.textContent=text
    message.dataset.transient=String(transient)
    message.classList.toggle('eo-error',bad)
  }
  function accept(data){
    if(!Array.isArray(data?.schedules)||!Array.isArray(data.history))throw Error('Invalid scheduler response. Refresh Operations.')
    snapshot=data
    if(visible())paint()
  }
  function refresh(){
    if(!visible())return
    if(lanQueue)return lanQueue.refresh()
    if(tab===3)return maintenance.open()
    refreshPlan()
    refreshUpdates()
    if(serverLost)return report('Server Control disconnected. Schedules and history may be outdated.',true,true)
    if(writing||loading){scheduled=true;return loading}
    const current=epoch
    loading=(async()=>{
      try{
        const data=await window.operationRequest('List',{})
        if(current!==epoch)return
        accept(data)
        if(message.dataset.transient==='true')report('')
      }catch(e){
        if(current!==epoch)return
        report(e.message||'Could not read schedules. Displayed data may be outdated.',true,true)
        log('ERROR','Could not refresh schedules and history. Retaining previous readings.')
      }finally{
        loading=null
        if(scheduled&&!writing){scheduled=false;queueMicrotask(refresh)}
      }
    })()
    return loading
  }
  function reset(){page=0;scroller.scrollTop=0;paint()}
  function paint(){
    if(tab===3)return
    if(!snapshot&&!hyActive.size&&!hyRecent.length&&!jobs.size&&!localHistory.length&&!updates.length&&!recordings.length&&!signature)return
    const schedules=snapshot?.schedules||[],events=snapshot?.history||[]
    const before=performance.now()
    const names=new Map(profiles.map(p=>[p.prefix,profileLabel(p)]))
    if(tab===2&&(updates.length||recordings.length))names.set(':desktop','ECC desktop')
    if(!lanQueue)for(const s of [...schedules,...events,...hyActive.values(),...hyRecent,...jobs.values(),...localHistory])if(!names.has(s.prefix))names.set(s.prefix,s.prefix+' · Missing profile')
    const current=filter.value,choices=JSON.stringify([...names])
    if(filters!==choices){
      filters=choices
      filter.replaceChildren(new Option('All servers',''))
      for(const [id,label] of names)filter.add(new Option(label,id))
      if(names.has(current))filter.value=current
    }
    if(create)create.disabled=!profiles.length||!!lanQueue&&!lanQueue.revisions.size
    const query=search.value.trim().toLowerCase()
    const history=tab===2
    const source=lanQueue?schedules:history?[...localHistory,...hyRecent,...events,...updates,...recordings]:tab===0?[...jobs.values(),...hyActive.values(),...schedules]:schedules
    const rows=source.filter(s=>{
      if(!lanQueue&&!tab&&!s.enabled||filter.value&&s.prefix!==filter.value)return false
      return !query||[names.get(s.prefix),s.kind,s.status,s.message,s.repeat].join(' ').toLowerCase().includes(query)
    }).sort((a,b)=>history?b.time-a.time:Number(!!b.manager)-Number(!!a.manager)||a.due-b.due)
    page=Math.min(page,Math.max(0,Math.ceil(rows.length/pageSize)-1))
    const start=page*pageSize,slice=rows.slice(start,start+pageSize)
    const key=JSON.stringify([choices,tab,page,rows.length,slice,!!query,filter.value,running?.id,!!reviewRecovery,lanQueue?.available])
    if(signature===key)return
    signature=key
    const focus=document.activeElement
    const focusId=focus?.closest('.eo-row')?.dataset.id,focusLabel=focus?.textContent
    const scroll=scroller.scrollTop
    prev.disabled=!page;next.disabled=start+pageSize>=rows.length
    count.textContent=rows.length>pageSize?(start+1)+'–'+(start+slice.length)+' of '+rows.length:rows.length+' '+['queued','schedules','events'][tab]
    table.replaceChildren()
    table.dataset.tab=tab
    const head=table.createTHead().insertRow()
    const headers=lanQueue&&!tab?['Start · local','Server','Operation','Status']:
      history?['Recorded','Server','Operation','Result','Details']:[tab===0?'Start · local':'Scheduled · local','Server','Operation','Repeat','Status','Actions']
    for(const h of headers)node(head,'th','',h)
    const body=table.createTBody()
    if(!rows.length){
      const empty=node(body.insertRow(),'td','eo-empty')
      empty.colSpan=head.cells.length
      if(lanQueue&&!lanQueue.available)empty.textContent='Operation status unavailable.'
      else if(query||filter.value)empty.textContent='No matching operations.'
      else if(lanQueue)empty.textContent='No operations to show.'
      else empty.textContent=history?'No recorded operations yet.':!tab&&reviewRecovery?'No scheduled tasks. Recovery still needs your review above.':!profiles.length?'Add a server profile to schedule operations.':!tab?'No upcoming actions. Schedule an operation or resume a paused schedule.':'No schedules yet.'
    }
    for(const s of slice){
      const row=body.insertRow()
      row.className='eo-row'
      if(s.id)row.dataset.id=s.id
      node(row,'td','',lanQueue&&!s.due?'—':date.format(history?s.time:s.due))
      const server=node(row,'td','eo-server',names.get(s.prefix))
      server.dataset.tip=server.textContent
      const p=profile(s.prefix)
      if(p)server.insertAdjacentHTML('afterbegin',icon(p.id))
      const kind=node(row,'td','eo-kind',s.kind)
      kind.insertAdjacentHTML('afterbegin',ico(s.manager?'clock':({Start:'play',Restart:'refresh',Stop:'stop'})[s.kind]||'clock'))
      if(!history&&(!lanQueue||tab))node(row,'td','',cadence(s))
      const executing=s.manager||running&&s.id===running.id
      const state=lanQueue&&!tab||history||s.manual?s.status:executing?'Running':s.enabled?'Scheduled':'Inactive'
      const badge=node(row,'td','eo-state',state)
      badge.dataset.status=state
      if(lanQueue&&!tab)continue
      if(history){
        const detail=node(row,'td','eo-detail')
        node(detail,'span','',s.message)
        detail.dataset.tip=s.message||''
        if(s.message)button(detail,'Details',()=>viewEvent(s),'eo-detail-button').setAttribute('aria-label','View operation details')
        continue
      }
      const actions=node(row,'td','eo-actions')
      if(s.manual){
        const cancel=button(actions,'Cancel',s.cancel)
        cancel.disabled=s.status==='Running'||s.status==='Cancel requested'
        cancel.dataset.tip=s.status==='Running'?'Already dispatched. Wait for process verification.':'Cancel before dispatch'
        continue
      }
      if(s.cancelMod){
        actions.dataset.tip=s.message
        button(actions,'Cancel',s.cancelMod).disabled=!!s.cancelling
        badge.textContent=s.message
        continue
      }
      if(s.manager){actions.textContent=actions.dataset.tip=s.message;continue}
      if(executing){actions.textContent='In progress';continue}
      const active=s.enabled
      button(actions,'Edit',()=>edit(s)).disabled=!!lanQueue&&!p?.setup?.revision
      button(actions,active?'Pause':'Resume',()=>review(active?'Pause':'Resume',s)).disabled=!active&&!p
      if(tab===0)button(actions,'Run now',()=>review('Run',s)).disabled=!p||!!reviewRecovery
      else button(actions,'Delete',()=>review('Delete',s),'eo-delete')
      if(focusId&&focusId===s.id)[...actions.children].find(b=>b.textContent===focusLabel)?.focus({preventScroll:true})
    }
    scroller.scrollTop=scroll
    log('PERF','Rendered compact operations list',performance.now()-before)
  }
  function modal(title){
    const d=node(root,'dialog','eo-editor')
    d.setAttribute('aria-label',title)
    const heading=node(d,'h2','',title)
    heading.insertAdjacentHTML('afterbegin',ico('clock'))
    d.oncancel=e=>{if(writing)e.preventDefault()}
    d.onclose=()=>d.remove()
    return d
  }
  function viewEvent(s){
    const d=modal('Operation details')
    node(d,'strong','',s.kind+' · '+target(s))
    node(d,'p','',date.format(s.time)+' · '+s.status)
    node(d,'p','eo-message',s.message||'No additional details.')
    button(d,'Close',()=>d.close())
    d.showModal()
  }
  function edit(s){
    const d=modal(s?'Edit schedule':'Schedule Operation')
    const form=node(d,'form','eo-form')
    const input=(name,label,options,value)=>{
      const field=node(form,'label','',label)
      const control=node(field,Array.isArray(options)?'select':'input')
      if(Array.isArray(options))for(const [v,text] of options)control.add(new Option(text,v))
      else control.type=options
      control.name=name;control.required=true;control.value=value
      return control
    }
    const prefix=input('prefix','Server',profiles.map(p=>[p.prefix,profileLabel(p)]),s?.prefix||profile(filter.value)?.prefix||profiles[0]?.prefix)
    const kind=input('kind','Operation',['Start','Stop','Restart'].map(k=>[k,k]),s?.kind||'Start')
    const due=input('due','First run · local time','datetime-local',local(s?.due??Math.ceil(Date.now()/60000+5)*60000))
    due.step=1
    const repeat=input('repeat','Repeat',[['Once','Once'],['Daily','Daily'],['Weekly','Weekly'],['Interval','Custom interval']],s?.repeat||'Once')
    const minutes=input('minutes','Interval in minutes','number',s?.minutes||60)
    minutes.min=1;minutes.max=525600;minutes.step=1
    repeat.onchange=()=>{minutes.disabled=minutes.parentElement.hidden=repeat.value!=='Interval'}
    repeat.onchange()
    node(form,'p','eo-help','Daily and weekly runs follow the ECC host clock. First run uses the clock on this device. Intervals use elapsed minutes. Keep ECC open. Runs over two minutes late are skipped.')
    if(s)node(form,'p','eo-help','Saving approves the selected profile’s current settings and enables this schedule.')
    const error=node(form,'output')
    const actions=node(form,'div','eo-controls')
    button(actions,'Cancel',()=>d.close())
    button(actions,'Review',null,'primary').type='submit'
    form.onsubmit=e=>{
      e.preventDefault()
      const p=profile(prefix.value),time=new Date(due.value).getTime()
      if(!p){error.textContent='Choose a saved profile.';return}
      if(!Number.isFinite(time)||time<=Date.now()){error.textContent='Select a future time.';return}
      if(local(time)!==(due.value.length===16?due.value+':00':due.value)){error.textContent='Choose a valid local time.';return}
      error.textContent=''
      form.hidden=true
      review('Save',{...(s?{id:s.id,version:s.version}:{}),prefix:p.prefix,profileRevision:p.setup?.revision,
        kind:kind.value,due:time,repeat:repeat.value,minutes:minutes.disabled?0:minutes.valueAsNumber,enabled:true},d,form)
    }
    d.showModal()
  }
  function review(op,s,editor,back){
    const label={Run:'Run now',Save:'Save schedule',Pause:'Pause',Resume:'Resume',Delete:'Delete'}[op]
    const d=editor||modal(label)
    const form=node(d,'form','eo-review')
    node(form,'strong','',s.kind+' · '+target(s))
    node(form,'p','',date.format(s.due)+' · '+cadence(s))
    const notice={Run:'Run immediately. This uses up a one-time schedule. A future recurring run stays scheduled.',
      Save:'Enable this operation using the selected server’s current settings.',
      Pause:'Keep this schedule and suspend future runs.',
      Resume:'Resume this schedule. Missed recurring runs will be skipped.',
      Delete:'Permanently remove this schedule. Existing history is retained.'}
    node(form,'p','',notice[op])
    // Hold values, never a mutable status row. A refresh can replace the game
    // while the operator is deciding whether to disconnect players.
    const needsTarget=op==='Run'&&s.kind!=='Start'
    const current=needsTarget&&profile(s.prefix)
    const reviewed=needsTarget&&current?.online&&!current.unknown&&current.setup?.revision===s.profileRevision&&
      Number.isSafeInteger(current.pid)&&current.pid>0&&Number.isSafeInteger(current.started)&&current.started>0?
      {prefix:s.prefix,kind:s.kind,profileRevision:s.profileRevision,pid:current.pid,started:current.started,gameIdentity:current.gameIdentity}:null
    if(needsTarget)node(form,'p',reviewed?'':'eo-warning',reviewed?
      'PID '+reviewed.pid+' · Started '+date.format(reviewed.started):
      'No matching running server. Refresh Server Control and review this schedule again.')
    const expired=op==='Resume'&&s.repeat==='Once'&&s.due<=Date.now()
    if(expired)node(form,'p','eo-warning','Edit this expired one-time schedule and choose a new time.')
    if(!['Pause','Delete'].includes(op)&&s.kind!=='Start')node(form,'p','eo-warning','Players will be disconnected. Unsaved progress may be lost.')
    const error=node(form,'output')
    const actions=node(form,'div','eo-controls')
    const cancel=button(actions,back?'Back':'Cancel',()=>{
      if(!back)return d.close()
      form.remove();back.hidden=false;back.querySelector('[type=submit]').focus()
    })
    const submit=button(actions,label,null,op==='Delete'?'eo-delete':'primary')
    submit.type='submit';submit.disabled=expired||(needsTarget&&!reviewed)
    form.onsubmit=async e=>{
      e.preventDefault()
      if(writing)return
      if(op==='Save'&&s.due<=Date.now()){error.textContent='Go back and choose a future time.';return}
      if(op==='Run'&&reviewRecovery){
        error.textContent='Recovery paused this operation. Close this review and select Resume actions in Operations.'
        log('CONTEXT','Withheld Run now because recovery began during review.')
        return
      }
      writing=true;epoch++
      const started=performance.now()
      log('DEBUG','Submitting the reviewed schedule action '+op)
      submit.disabled=cancel.disabled=true
      error.textContent='Waiting for ECC…'
      log('CONTEXT','Confirmed schedule action '+op)
      try{
        if(needsTarget){
          const p=profile(s.prefix)
          if(!reviewed||!p?.online||p.unknown||p.pid!==reviewed.pid||p.started!==reviewed.started||p.gameIdentity!==reviewed.gameIdentity||p.setup?.revision!==reviewed.profileRevision){
            log('CONTEXT','Withheld Run now because the reviewed server identity changed.')
            throw Error('The running server changed. Close this dialog and review Run now again. No command was sent.')
          }
        }
        const args=op==='Save'?s:{id:s.id,version:s.version,...reviewed}
        let result
        if(lanQueue){
          if(!lanQueue.manage||!['Save','Pause','Resume','Delete'].includes(op))throw Error('Schedule changes require owner access.')
          const {enabled,...payload}=args
          result=await lanQueue.manage(op.toLowerCase(),payload)
          acceptSchedules(result)
        }else{
          result=await window.operationRequest(op,args)
          accept(result)
        }
        d.close()
        if(op==='Run'){
          // Only the synchronous offline preview completes at the head of history.
          const event=nativeProfiles?result.outcome:result.history[0]
          if(event?.id===s.id&&event.prefix===s.prefix&&event.kind===s.kind&&
             typeof event.status==='string'&&typeof event.message==='string'){
            report(s.kind+' ['+s.prefix+'] · '+event.status+' · '+event.message,event.status!=='Succeeded')
          }else{
            log('ERROR','Run now returned no matching result. Check Operations History and server status before retrying.')
            report('Result unavailable. Check History and server status before retrying.',true)
          }
        }else report(label+' confirmed.')
        if(op==='Save'){
          if(filter.value)filter.value=s.prefix
          search.value='';selectTab(lanQueue?1:0)
        }
      }catch(err){
        error.textContent=err.message||'ECC could not confirm the operation. Refresh before retrying.'
        log('ERROR','Schedule action '+op+' could not be confirmed')
        submit.disabled=cancel.disabled=false
      }finally{
        writing=false
        log('PERF','Schedule action '+op+' including list refresh',performance.now()-started)
        if(scheduled){scheduled=false;refresh()}
      }
    }
    if(!editor)d.showModal()
    cancel.focus()
  }
  function selectTab(index){
    log('DEBUG','Switching operations lists.')
    tab=index
    if(lanQueue){
      for(const [i,b] of [...tabsBar.children].entries())b.setAttribute('aria-pressed',String(i===tab))
      snapshot=tab?lanQueue.detail:lanQueue.summary
      report('')
      reset()
      if(tab)lanQueue.fetchSchedules()
      else lanQueue.refresh()
      return
    }
    refreshUpdates()
    for(const [i,b] of [...tabsBar.children].entries())b.setAttribute('aria-pressed',String(i===tab))
    log('CONTEXT','Opened '+tabs[tab])
    for(const control of [create,filter.parentElement,scroller,message.parentElement])control.hidden=tab===3
    if(planBar)planBar.hidden=true
    if(tab===3)return maintenance.open()
    maintenance?.close()
    refreshPlan()
    reset()
  }
  function buildQueue(onRefresh){
    const tools=node(root,'div','eo-tools')
    filter=node(tools,'select')
    filter.setAttribute('aria-label','Filter by server')
    filter.onchange=reset
    search=node(tools,'input')
    search.type='search';search.placeholder='Search operations';search.setAttribute('aria-label',search.placeholder)
    search.oninput=reset
    count=node(tools,'span','eo-count')
    node(tools,'i')
    prev=button(tools,'‹',()=>{page--;scroller.scrollTop=0;paint()})
    next=button(tools,'›',()=>{page++;scroller.scrollTop=0;paint()})
    prev.disabled=next.disabled=true
    prev.setAttribute('aria-label','Previous page');next.setAttribute('aria-label','Next page')
    button(tools,'Refresh',onRefresh,'','refresh')
    banner=node(root,'div','eo-running')
    banner.setAttribute('role','status')
    scroller=node(root,'div','eo-scroll')
    table=node(scroller,'table')
    table.setAttribute('aria-label','Server operations')
    const bottom=node(root,'div','eo-bottom')
    message=node(bottom,'output')
    return bottom
  }
  // Keep schedule identity and revision out of the read-only queue.
  function acceptSchedules(data){
    if(!Array.isArray(data?.profiles)||!Array.isArray(data?.schedules))throw Error('Invalid schedule data.')
    const permitted=new Set(profiles.map(p=>p.prefix))
    lanQueue.revisions=new Map(data.profiles.filter(p=>permitted.has(p.prefix)).map(p=>[p.prefix,p.revision]))
    for(const p of profiles)p.setup={revision:lanQueue.revisions.get(p.prefix)}
    lanQueue.detail={schedules:data.schedules.filter(s=>permitted.has(s.prefix)),history:[]}
    if(tab===1)snapshot=lanQueue.detail
    paint()
  }
  function acceptLan(data){
    if(!lanQueue||!data||!root.isConnected)return
    profiles=(data.servers||[]).map(s=>({prefix:s.prefix,profile:s.name||s.game||s.prefix,id:s.gameId||'custom',
      setup:{revision:lanQueue.revisions.get(s.prefix)}}))
    const permitted=new Set(profiles.map(p=>p.prefix))
    lanQueue.available=Array.isArray(data.operations)
    lanQueue.summary={schedules:lanQueue.available?data.operations.filter(s=>permitted.has(s.prefix)).map(s=>({
      prefix:s.prefix,kind:s.action,status:s.state,due:Number.isFinite(s.next)&&s.next>0&&s.next<=8640000000000000?s.next:0
    })):[],history:[]}
    if(tab===0)snapshot=lanQueue.summary
    if(visible())paint()
  }
  function mountLan(container,data,manage,read){
    if(!lanQueue||root!==container||!container.contains(table)){
      root=container
      root.replaceChildren()
      root.classList.add('ecc-ops')
      page=tab=0
      filters=signature=undefined
      lanQueue={manage,revisions:new Map(),detail:{schedules:[],history:[]},fetchSchedules:async()=>{
        if(!manage||writing||lanQueue.reading)return
        const queue=lanQueue
        queue.reading=true
        const id=++epoch
        try{
          const result=await manage('schedules',{})
          if(id===epoch){acceptSchedules(result);report('')}
        }catch{if(id===epoch)report('Could not load schedules. Refresh to retry.',true)}
        finally{queue.reading=false}
      },refresh:async()=>{
        if(tab===1)return lanQueue.fetchSchedules()
        try{
          const result=await read()
          if(!result)throw Error()
          acceptLan(result)
        }catch{report('Refresh failed. Displayed operations may be outdated.',true,true)}
      }}
      const bar=node(root,'div','eo-bar')
      node(bar,'h2','','Operations').insertAdjacentHTML('afterbegin',ico('Operations'))
      tabsBar=node(bar,'div','eo-tabs')
      button(tabsBar,tabs[0],()=>selectTab(0)).setAttribute('aria-pressed','true')
      if(manage){
        button(tabsBar,tabs[1],()=>selectTab(1)).setAttribute('aria-pressed','false')
        node(bar,'i')
        create=button(bar,'Schedule Operation',()=>edit(),'primary eo-create','plus')
        create.disabled=true
      }
      buildQueue(refresh)
      banner.hidden=true
    }
    acceptLan(data)
    if(manage)lanQueue.fetchSchedules()
  }
  function mount(container,list){
    root=container;profiles=list
    if(!root.classList.contains('ecc-ops')){
      root.classList.add('ecc-ops')
      const bar=node(root,'div','eo-bar')
      node(bar,'h2','','Operations').insertAdjacentHTML('afterbegin',ico('Operations'))
      tabsBar=node(bar,'div','eo-tabs')
      tabs.forEach((t,i)=>{
        if(i!==3||(window.eccMaintenanceTab&&window.planningRequest))button(tabsBar,t,()=>selectTab(i))
      })
      node(bar,'i')
      create=button(bar,'Schedule Operation',()=>edit(),'primary eo-create','plus')
      create.disabled=true
      recordingRow=node(root,'div','eo-recording eo-rec-status')
      recordingRow.hidden=true
      node(recordingRow,'strong','','● Diagnostic Recording')
      recordingLabel=node(recordingRow,'span')
      button(recordingRow,'Recording settings',()=>window.eccSettings.openLogging(),'','settings')
      recoveryBar=node(root,'div','eo-recovery')
      recoveryBar.hidden=!reviewRecovery
      node(recoveryBar,'strong','','Recovery · Actions paused')
      node(recoveryBar,'span','','Check for servers still running outside ECC. Resuming enables new starts and may run overdue tasks.')
      button(recoveryBar,'Resume actions',()=>reviewRecovery?.(),'primary')
      const bottom=buildQueue(refresh)
      node(bottom,'span','','Keep ECC open · Runs over 2 min late are skipped')
      maintenance=window.eccMaintenanceTab?.({root,node,button,modal,date,local,profileLabel,profiles:()=>profiles,
        visible:()=>visible()&&tab===3,blocked:()=>serverLost||!!reviewRecovery})
      if(maintenance&&window.planningRequest){
        planBar=node(root,'div','eo-recording')
        planBar.hidden=true
        planBar.dataset.plan='status'
        planBar.setAttribute('role','status')
        planTitle=node(planBar,'strong')
        planDetail=node(planBar,'span')
        button(planBar,'View maintenance',()=>selectTab(3))
        recoveryBar.after(planBar)
      }
      report('Reading schedules…',false,true)
      selectTab(0)
    }
    paintRecording()
    progress(running)
    if(hyActive.size||hyRecent.length||jobs.size||localHistory.length||signature)paint()
    clearInterval(timer)
    timer=setInterval(()=>{if(!visible()){clearInterval(timer);return}if(tab!==3)refresh()},6000)
    return refresh()
  }
  document.addEventListener('visibilitychange',()=>{if(visible()){if(lanQueue)paint();else mount(root,profiles)}})
  const idleForUpdate=()=>!writing&&!running&&!jobs.size&&!hyActive.size&&!reviewRecovery&&!maintenance?.writing()
  let lanRefresh=0,lanReading=false,lanRows
  function browserSnapshot(){
    if(typeof window.operationRequest!=='function'||serverLost)return null
    if(!loading&&!writing&&!lanReading&&Date.now()>=lanRefresh){
      lanReading=true
      const start=performance.now()
      log('DEBUG','Reading the queue for connected browsers.')
      Promise.resolve().then(()=>window.operationRequest('List',{})).then(data=>{
        lanRows=data.schedules.map(s=>({prefix:s.prefix,action:s.kind,state:s.enabled?'Scheduled':'Paused',next:s.due}))
        log('CONTEXT','Refreshed browser schedules without command text.')
      }).catch(()=>{lanRows=null;log('ERROR','Browser schedule refresh failed. Check Operations.')})
        .finally(()=>{lanRefresh=Date.now()+6000;lanReading=false;log('PERF','Browser queue refresh',performance.now()-start)})
    }
    const active=[...jobs.values(),...hyActive.values()].map(s=>({
      prefix:s.prefix,action:s.manager&&!s.manual?'Maintenance':s.kind,state:'Running',next:s.due
    }))
    return lanRows||active.length?[...active,...(lanRows||[])]:null
  }
  return {mount,mountLan,acceptLan,refresh,progress,recording,hytale,lifecycleJob,trackMod,setRecovery,idleForUpdate,browserSnapshot}
})()

;globalThis.eccScriptTrace?.('finish','operations.js');
