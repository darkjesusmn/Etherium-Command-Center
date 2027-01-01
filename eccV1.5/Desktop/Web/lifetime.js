;globalThis.eccScriptTrace?.('start','lifetime.js');
// Lifecycle decisions run in the trusted shell. Only the native worker owns processes.
(() => {
  'use strict'
  const {ask,error}=window.eccPatch
  const cancel={value:'cancel',label:'Cancel'}
  const choice=(value,label,danger=false)=>({value,label,danger})
  const log=(level,text,ms)=>window.eccDiagnostic(level,'Desktop lifetime',text,ms)
  const request=op=>nativeProfiles?window.eccLifetimeRequest(op):Promise.resolve({})
  let generation=0
  document.addEventListener('input',()=>generation++,true)
  window.eccDraftGeneration=()=>generation
  const busy=()=>serverBatch||window.eccChangesPending()||[...destinations.values()].some(d=>d.sending)||
    profiles.some(p=>p.pending||p.editor?.saving||p.editor?.workspace?.busy||Object.values(p.tools||{}).some(t=>t?.busy))
  window.eccToolDrafts=(p,name)=>{
    const e=p.editor
    if(!name||name==='Config Editor'){
      for(const d of e?.workspace?.tabs.values()||[])if(d.draft!==d.text||d.changes?.size)return true
    }
    if(!name||name==='Server Commands'){
      if(p.tools?.['Server Commands']?.draft?.trim())return true
    }
    return name?!!Object.keys(e?.drafts?.[name]||{}).length:Object.values(e?.drafts||{}).some(d=>Object.keys(d).length)
  }
  window.eccReviewClose=async(w,p,name,finish)=>{
    if(w.dataset.reviewing)return
    // Closing this view never closes the worker or cancels its operation.
    if(name==='Server Control')return finish()
    const started=performance.now(),stamp=generation
    const blocked=()=>p.tools?.[name]?.busy||p.editor?.saving||p.editor?.workspace?.busy||
      (name==='Server Commands'&&(window.eccChangesPending()||destinations.get(p.name)?.sending))
    if(!blocked()&&!window.eccToolDrafts(p,name))return finish()
    w.dataset.reviewing='1'
    log('DEBUG','Reviewing pending work before closing a desktop tool.')
    try{
      if(blocked()){
        // Leave the working tool mounted so its draft and callback remain valid.
        w.querySelector('[data-tip="Minimize"]')?.click()
        log('CONTEXT','Minimized a working tool without cancelling its operation.')
        return
      }
      const answer=await ask({title:'Close '+name+'?',tone:'warning',message:'Unsaved work for '+p.prefix+' is still open. You can keep the draft for this session or discard it.',
        choices:[cancel,choice('keep','Keep draft'),choice('discard','Discard and close',true)]})
      if(!['keep','discard'].includes(answer)||!w.isConnected||sim!==p)return
      if(generation!==stamp||blocked())return await error('Work changed','Review the current draft and close again.')
      if(answer==='discard'){
        if(name==='Config Editor')delete p.editor.workspace
        else if(name==='Server Commands')delete p.tools[name]
        else delete p.editor.drafts[name]
      }
      finish()
      log('CONTEXT',answer==='keep'?'Closed the tool with its draft retained.':'Discarded the selected tool draft and closed it.')
    }catch(e){log('CONTEXT','ECC could not confirm the tool was closed. A pending task may still be running.');log('ERROR','Tool closure failed. Check the current desktop and verify the draft and task status before retrying.');throw e}
    finally{delete w.dataset.reviewing;log('PERF','Tool close review including operator time.',performance.now()-started)}
  }
  const dialogOpen=()=>document.querySelector('dialog[open]')
  let exiting=false,reviewing=false
  const recovery=document.createElement('button')
  recovery.id='session-recovery'
  recovery.hidden=true
  recovery.textContent='Recovery · actions paused'
  document.querySelector('footer').prepend(recovery)

  function draftNotice(){
    const config=profiles.some(p=>{
      const e=p.editor
      return e && ([...(e.workspace?.tabs.values()||[]),...e.docs].some(d=>d.draft!==d.text||!!d.changes?.size)||
        Object.values(e.drafts).some(d=>Object.keys(d).length))
    })
    const unsent=message.value.trim()||[...drafts.values()].some(t=>t.trim())
    const commands=profiles.some(p=>p.tools?.['Server Commands']?.draft?.trim())
    return [config?'Unsaved editor changes will be lost.':'',unsent?'Unsent Live Logs messages will be lost.':'',
      commands?'Unsent drafts in Server Commands will be lost.':'',
      'Other unsaved drafts will be discarded.'].filter(Boolean).join(' ')
  }
  const grip=document.getElementById('logGrip'),drawer=document.getElementById('logs')
  let drag=null,paint=0
  function resetDrawer(){
    document.body.style.removeProperty('--drawer-size')
    log('CONTEXT','Restored the default Live Logs height.')
  }
  if(grip){
    const baseHeight=()=>{
      const style=getComputedStyle(drawer)
      const unit=parseFloat(getComputedStyle(document.documentElement).fontSize)
      return drawer.offsetHeight+2*parseFloat(style.marginTop)-(document.getElementById('composer').hidden?0:3.25*unit)
    }
    const apply=height=>{
      const t=performance.now()
      if(!Number.isFinite(height)){log('ERROR','Invalid Live Logs height. Restoring the default.');resetDrawer();return}
      document.body.style.setProperty('--drawer-size',Math.round(height)+'px')
      if(!drag)log('PERF','Applied a Live Logs resize request.',performance.now()-t)
    }
    new ResizeObserver(([entry])=>{
      if(entry.contentRect.height)grip.setAttribute('aria-valuenow',String(Math.round(100*entry.contentRect.height/innerHeight)))
    }).observe(drawer)
    grip.ondblclick=resetDrawer
    grip.onkeydown=e=>{
      if(!['ArrowUp','ArrowDown','Home'].includes(e.key))return
      e.preventDefault()
      if(e.key==='Home')resetDrawer()
      else apply(baseHeight()+(e.key==='ArrowUp'?24:-24))
    }
    grip.onpointerdown=e=>{
      if(e.button!==0||drag)return
      grip.setPointerCapture(e.pointerId)
      drag={id:e.pointerId,origin:e.clientY,height:baseHeight(),start:performance.now(),moves:0}
      log('DEBUG','Began resizing the Live Logs drawer.')
    }
    grip.onpointermove=e=>{
      if(drag?.id!==e.pointerId)return
      drag.next=drag.height+drag.origin-e.clientY
      if(!paint)paint=requestAnimationFrame(()=>{paint=0;apply(drag.next);drag.moves++})
    }
    grip.onlostpointercapture=e=>{
      if(drag?.id!==e.pointerId)return
      if(paint){cancelAnimationFrame(paint);paint=0;apply(drag.next);drag.moves++}
      log('PERF','Live Logs drag including pointer time, '+drag.moves+' updates.',performance.now()-drag.start)
      drag=null
      log('CONTEXT','Live Logs resized. Press Home on the separator to reset its height.')
    }
  }
  function restorePanes(){
    resetDrawer()
    if(document.body.classList.contains('collapsed'))document.getElementById('collapse').click()
    if(!desk.hidden){
      for(const app of desk.querySelectorAll('.window'))fit(app)
      window.eccCustomize.arrange()
    }
    log('CONTEXT','Restored visible panes and Live Logs without resetting saved layouts.')
  }
  window.addEventListener('keydown',e=>{
    if(e.ctrlKey&&e.shiftKey&&e.code==='KeyT'&&!e.altKey){
      e.preventDefault()
      restorePanes()
      if(nativeProfiles)request('Recover').catch(()=>log('ERROR','Unable to reposition the window.'))
    }
  })
  window.eccTray=action=>{
    if(action==='Recover window'){restorePanes();return}
    if(exiting||dialogOpen())return
    if(action==='Maintenance')return window.eccMaintenance()
    if(action==='Start all'||action==='Stop all'){
      window.eccSettings.leave(()=>{
        home.click()
        const b=document.getElementById(action==='Start all'?'startAll':'stopAll')
        if(b.disabled)error('No eligible servers','Check the server overview for current status and pending work.')
        else b.click()
      })
      return
    }
    Array.from(document.querySelectorAll('nav button:not(.game)')).find(b=>b.dataset.tip===action)?.click()
  }

  function displayRecovery(paused){
    recovery.hidden=!paused
    window.eccOperations.setRecovery(paused?()=>review(true):null)
  }
  async function review(inOperations=false){
    if(reviewing||dialogOpen())return
    reviewing=true
    try{
      const response=await ask({title:'Review the interrupted session',tone:'warning',
        message:'ECC could not confirm a clean shutdown or the interface stopped responding. Scheduled actions and new launches are paused. Check for game servers still running outside ECC before resuming. ECC will not take control of an old process by its PID. Overdue operations may run when resumed.',
        choices:[choice('cancel','Keep paused'),...inOperations?[]:[choice('queue','Review queue')],choice('resume','Resume actions',true)]})
      if(response==='queue')opsNav.click()
      if(response==='resume'){
        const state=await request('Resume')
        if(state.recovery)throw Error('Recovery still active')
        displayRecovery(false)
        record('Automatic operations resumed after recovery review.','INFO','Program')
      }
    }catch{await error('Recovery is still paused','Check Program logs and retry recovery.')}
    finally{reviewing=false}
  }
  recovery.onclick=()=>review()
  async function reload(){
    if(busy())return error('Reload postponed','Wait for the pending operation or file write to finish.')
    const stamp=generation
    const ok=await ask({title:'Reload the interface?',tone:'warning',
      message:(nativeProfiles?'ECC keeps its server worker and schedules. Profiles and command catalogs will be read again.':'Simulated services reset on reload.')+' '+draftNotice(),
      choices:[cancel,choice('reload','Reload UI',true)]})
    if(ok==='reload'&&(busy()||generation!==stamp))return error('Work changed','Review your drafts and pending operations again.')
    if(ok==='reload'){
      log('CONTEXT','Operator requested an interface reload.')
      location.reload()
    }
  }
  async function reconnect(){
    if(!discordState?.connected)return showDiscord()
    if(await ask({title:'Reconnect the Discord bot?',message:'Chat and replies will pause during reconnect. Game servers stay online.',
      choices:[cancel,choice('reconnect','Reconnect')]})!=='reconnect')return
    try{
      acceptDiscord(await window.discordRequest('Disconnect',{}))
      acceptDiscord(await window.discordRequest('Connect',{}))
      showDiscord()
    }catch{await error('Discord reconnect failed','Review Bot Settings and connection status before retrying.')}
  }
  async function maintenance(){
    if(dialogOpen()||exiting)return
    const op=await ask({title:'Recovery & exit',tone:'info',
      message:nativeProfiles?'Restore misplaced panes or refresh the interface. Restart and exit require a separate review.':'Offline preview. Restart and exit show the review without closing Chrome or changing real servers.',
      choices:[cancel,choice('recover','Restore panes'),...(nativeProfiles?[choice('commands','Reload commands & profiles')]:[]),choice('reload','Reload UI & profiles'),choice('bot','Reload bot'),choice('restart','Restart ECC…'),choice('exit','Exit ECC…',true)]})
    if(op==='commands'){
      if(busy())return error('Refresh postponed','Wait for active work to finish.')
      try{await ask({title:'Commands & profiles',message:await window.eccRefreshCommands(),choices:[choice('ok','OK')]})}
      catch(e){await error('Refresh postponed',e.message)}
    }
    if(op==='recover'){restorePanes();await request('Recover')}
    if(op==='reload')await reload()
    if(op==='bot')await reconnect()
    if(op==='exit'||op==='restart')await exit(op==='restart')
  }
  window.eccMaintenance=()=>window.eccSettings.leave(maintenance)
  function blockInput(on,step,started){
    for(const node of document.querySelectorAll('body > main,body > #logs,body > footer'))node.inert=on
    document.body.classList.toggle('ecc-shutting-down',on)
    if(on){
      // Existing display ticks update this elapsed clock. Preparation and
      // process drain have no measurable completion percentage.
      window.eccExitMessage=()=>step+' · '+duration(Math.max(0,(performance.now()-started)/1000))+' elapsed'
      document.body.dataset.exitProgress=window.eccExitMessage()
    }else{
      window.eccExitMessage=null
      delete document.body.dataset.exitProgress
    }
  }
  function showExitNotice(p,problem){
    let notice=document.getElementById('exitNotice')
    if(!notice){
      notice=document.createElement('aside')
      notice.id='exitNotice'
      notice.innerHTML='<div role="status"></div><button type="button">View control</button><button type="button" aria-label="Dismiss">×</button>'
      document.body.append(notice)
    }
    const [text,view,dismiss]=notice.children
    const update=()=>{
      if(problem){
        view.hidden=true
        window.eccFeedback(text,problem)
        window.eccUpdateExitNotice=null
        return
      }
      const stage=shutdownStage(p)
      const detail=stage?stage.label+'. '+stage.detail:p.pending||'Operation finished. You can review the result and close ECC again.'
      if(window.eccFeedback){
        const info=shutdownFeedback(p,stage)||{state:p.pending?'pending':'stale',reason:p.pending?
          'Wait for the server operation before exiting.':'Review Server Control before attempting to exit again.'}
        window.eccFeedback(text,{...info,title:'ECC is still open · '+p.prefix})
      }else updateDisplayText(text,'ECC is still open · '+p.prefix+' · '+detail)
      view.hidden=!profiles.includes(p)
      if(!stage&&!p.pending)window.eccUpdateExitNotice=null
    }
    const hide=()=>{notice.hidden=true;window.eccUpdateExitNotice=null;window.eccFeedback?.(text,null)}
    dismiss.onclick=hide
    view.onclick=()=>{
      hide()
      if(profiles.includes(p)){switchDesktop(p);bringTool('Server Control')}
    }
    if(notice.hidden||!window.eccUpdateExitNotice)log('CONTEXT','Kept ECC open and showed the pending server operation.')
    notice.hidden=false
    window.eccUpdateExitNotice=update
    update()
  }
  let detaching=false
  async function emergencyExit(reason){
    if(!nativeProfiles||dialogOpen()||detaching)return
    const writing=()=>window.eccChangesPending()||profiles.some(p=>p.editor?.saving||p.editor?.workspace?.busy||Object.values(p.tools||{}).some(t=>t?.busy))
    if(writing())return error('Exit paused','Finish the pending file or tool operation first.')
    const stamp=generation
    const answer=await ask({title:'Exit ECC without stopping servers?',tone:'warning',
      message:[reason,'ECC will send no further saves or stops. Submitted commands cannot be recalled. Games and their console worker may continue unmanaged. Discord and scheduling will stop. Check processes before resuming recovery on the next launch.',draftNotice()].filter(Boolean).join('\n\n'),
      choices:[cancel,choice('leave','Exit ECC without stopping servers',true)]})
    if(answer!=='leave')return
    if(writing()||generation!==stamp)return error('Exit paused','Changes occurred during review. Check them before exiting.')
    log('CONTEXT','Operator confirmed exit without additional server commands. Recovery will remain paused.')
    detaching=true
    try{await request('ExitWithoutStop')}
    catch(e){detaching=false;throw e}
  }
  async function exit(restart){
    if(detaching)return
    if(exiting){
      if(!restart&&profiles.some(p=>p.pending||p.shutdown))await emergencyExit('A shutdown is already underway.').catch(e=>error('Exit paused',e.message))
      return
    }
    if(dialogOpen()){
      if(!document.querySelector('.patch-decision[open]'))await error('Finish the current dialog','Complete or cancel the open task before closing ECC.')
      return
    }
    exiting=true
    const started=performance.now()
    log('DEBUG',restart?'Checking restart prerequisites.':'Checking shutdown prerequisites.')
    let prepared=false,closing=false
    try{
      const state=await request('State')
      const active=profiles.find(p=>p.shutdown&&!shutdownStage(p).failed)||profiles.find(p=>p.pending)
      if(active&&!state.lost){
        showExitNotice(active)
        if(!restart&&nativeProfiles&&active.shutdown)return await emergencyExit(active.prefix+' · '+shutdownStage(active).detail)
        return
      }
      if(busy()||state.working){
        const saving=profiles.find(p=>p.editor?.saving||p.editor?.workspace?.busy)
        const tool=profiles.flatMap(p=>Object.entries(p.tools||{})).find(([,t])=>t?.busy)
        const reason=saving?'A profile or config write for '+saving.prefix+' is pending.':tool?tool[0]+' is busy.':state.working?'Server Control is completing a request.':'An application change or message is pending.'
        return await error('ECC is still open',reason+' Review the operation before exiting.')
      }
      if(state.lost){
        if(restart)return await error('Restart paused','Server control disconnected. Confirm game shutdown and choose Exit ECC before reopening.')
        if(state.unresolved?.length)return await emergencyExit('Check the server processes · '+state.unresolved.join(', ')+'. Server control disconnected. Use the game console to stop the game safely. Do not launch another copy.')
        const answer=await ask({title:'Confirm manual shutdown',tone:'warning',
          message:'Server control disconnected. ECC cannot confirm shutdown of child processes. Check that all games, including Java and launchers, are stopped. Exiting will keep automatic actions paused on the next launch. '+draftNotice(),
          choices:[cancel,choice('checked','Games stopped · exit ECC',true)]})
        if(answer!=='checked'||!nativeProfiles)return
        if(busy())throw Error('Wait for pending changes and retry.')
        blockInput(true,'Checking manual shutdown with ECC',performance.now())
        await request('Prepare')
        prepared=true
        await request('ExitDisconnected')
        closing=true
        return
      }
      if(nativeProfiles&&window.eccProfilesLoaded&&profiles.length&&!state.lost)await pollServers()
      const blocked=profiles.filter(p=>p.shutdown||p.launcherPending)
      if(blocked.length){
        const details=blocked.map(p=>p.prefix+' · '+(p.shutdown?.message||'Server exit unconfirmed.')).join('\n')
        if(restart)return await error('Restart paused',details)
        return await emergencyExit(details)
      }
      if(!restart&&nativeProfiles&&(serverStatusError||profiles.some(p=>p.unknown)||state.busy&&!profiles.some(p=>p.online)))
        return await emergencyExit('ECC cannot verify all server processes. Check the game consoles before exiting.')
      if(state.busy&&(state.lost||serverStatusError||!profiles.some(p=>p.online)))
        return await error('Cannot confirm server status','Review Program logs and check running processes. ECC will stay open.')
      const selected=profiles.filter(p=>p.online).map(p=>({p,pid:p.pid,started:p.started,gameIdentity:p.gameIdentity,revision:p.setup?.revision}))
      const action=restart?'Restart':'Exit'
      const list=selected.map(({p})=>p.profile+' ['+p.prefix+'] · '+(p.players??'unknown')+' players').join('\n')
      const warning=state.lost?'ECC cannot confirm a stop. Automatic actions will be paused on the next startup.':list?'ECC must stop these servers first. Players will disconnect and unsaved progress may be lost.\n'+list:'No managed servers are currently reported online.'
      const stamp=generation
      const result=await ask({title:action+' ECC?',tone:'warning',
        message:[!nativeProfiles?'Preview only. Chrome and your servers will stay open.':'',state.lost?'The server worker is unavailable. Check for remaining processes manually.':'',warning,
          'The Discord bot and scheduler will stop. '+draftNotice()].filter(Boolean).join('\n\n'),
        choices:[cancel,...(state.tray&&!restart?[choice('hide','Hide to tray')]:[]),
          ...(list&&nativeProfiles&&!restart?[choice('leave','Exit without stopping…')]:[]),
          choice('confirm',list&&!state.lost?'Stop servers and '+action.toLowerCase():action+' ECC',true)]})
      if(result==='hide')return await request('Hide')
      if(result==='leave')return await emergencyExit(list)
      if(result!=='confirm'||!nativeProfiles)return
      if(stamp!==generation)throw Error('A draft changed. Review before exiting.')
      if(busy())throw Error('A new operation has started. Wait for it to finish before exiting.')
      const confirmedAt=performance.now()
      blockInput(true,'Preparing to '+action.toLowerCase()+' ECC',confirmedAt)
      await request('Prepare')
      prepared=true
      if(selected.length && !state.lost){
        await pollServers()
        if(serverStatusError||selected.some(({p,pid,started,revision})=>serverLocked(p)||p.pid!==pid||p.started!==started||p.setup.revision!==revision))
          throw Error('Server status changed. Review the dashboard before retrying.')
        blockInput(true,'Stopping managed servers before '+action.toLowerCase(),confirmedAt)
        await runServers('Stop',selected)
        await pollServers()
        const unresolved=selected.find(({p})=>p.online||p.serverError||p.shutdown)?.p
        if(serverStatusError||profiles.some(p=>p.online)||unresolved)
          throw Error(serverStatusError||(unresolved?unresolved.prefix+' · '+(unresolved.shutdown?.message||unresolved.serverError||'Server exit is unconfirmed. Open Server Control to check the process.'):'Server status changed. Review the dashboard before retrying.'))
      }
      if(busy())throw Error('A pending change still needs to finish.')
      blockInput(true,'Waiting for ECC to finish shutdown',confirmedAt)
      await request(restart?'Restart':'Exit')
      closing=true
    }catch(e){
      log('ERROR','Exit was not confirmed. Kept the desktop available for review.')
      if(prepared)await request('Cancel').catch(()=>log('ERROR','Could not cancel the pending exit. Check recovery status.'))
      blockInput(false)
      await error('ECC is still open',e.message||'Check Program logs and retry.')
      if(e.journal&&window.eccFeedback)showExitNotice(null,{title:'ECC is still open',started,
        state:e.interrupted?'interrupted':'failed',journal:e.journal,
        reason:'ECC could not confirm shutdown. Check Server Control and the Journal before trying again.'})
    }finally{
      if(!closing){blockInput(false);exiting=false}
      log('CONTEXT',closing?'The host accepted the exit request.':'The desktop remained open.')
      log('PERF','Exit review including operator response.',performance.now()-started)
    }
  }
  window.eccExit=restart=>window.eccSettings.leave(()=>exit(restart))
  if(nativeProfiles&&!window.eccLan)request('State').then(async state=>{
    displayRecovery(state.recovery)
    if(state.recovery){
      await window.eccSettingsReady
      record('Startup interrupted. Review the queue before resuming automatic actions.','WARN','Program')
      await review()
    }
  }).catch(()=>log('ERROR','Could not read desktop recovery status.'))
})()

;globalThis.eccScriptTrace?.('finish','lifetime.js');
