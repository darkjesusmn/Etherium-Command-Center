'use strict'
;globalThis.eccScriptTrace?.('start','maintenance.js')
window.eccMaintenanceTab=({root,node,button,modal,date,local,profileLabel,profiles,visible,blocked})=>{
  const page=node(root,'div','p12 eo-maintenance')
  page.hidden=true
  const notice=node(page,'output','eo-warning')
  notice.setAttribute('role','status')
  const view=node(page,'div','eo-maint-body')
  const log=(level,text,ms)=>window.eccDiagnostic?.(level,'Maintenance',text,ms)
  const terminal=p=>['Completed','Recovered','Cancelled'].includes(p?.status)
  const stepLabel=step=>step==='Save'?'Save policy check':step==='Update'?'Legacy update':step
  const eligible=()=>profiles().filter(p=>p.online&&!p.unknown&&!p.shutdown&&!p.pending&&!p.launcherPending&&
    !p.editor?.saving&&p.checked!==false&&/^[A-F0-9]{64}$/.test(p.setup?.revision)&&Number.isSafeInteger(p.pid)&&
    p.pid>0&&Number.isSafeInteger(p.started)&&p.started>0)
  const selected=prefix=>eligible().filter(p=>prefix==='*'||prefix===p.prefix)
  const targets=prefix=>selected(prefix).map(p=>({prefix:p.prefix,revision:p.setup.revision,pid:p.pid,started:p.started,gameIdentity:p.gameIdentity}))
  const title=p=>p.prefix==='*'?'Host · '+p.targets.join(', '):profileLabel(profiles().find(t=>t.prefix===p.prefix)||{profile:'Server',prefix:p.prefix})
  let plan,timer,loading=false,writing=false,epoch=0,dialog,rendered,formFor,updateForm,clock,failed=false
  function box(parent,label){
    const b=node(parent,'div','p12-box')
    if(label)node(b,'h3','',label)
    return b
  }
  function entry(parent,label,description,status,cls){
    const row=node(parent,'div','p12-entry'),name=node(row,'b','',label)
    node(name,'small','',description)
    return node(row,'strong',cls,status)
  }
  function schedule(){
    const form=node(view,'form','p12-split'),left=box(form,'Schedule maintenance'),right=box(form,'Run order')
    function field(name,text,type){
      const label=node(left,'label','',type==='checkbox'?'':text)
      const input=node(label,type==='select'?'select':'input')
      input.name=name
      if(type!=='select')input.type=type
      if(type==='checkbox')label.append(text)
      else input.required=true
      return input
    }
    const prefix=field('prefix','Target','select'),due=field('due','Begin countdown','datetime-local')
    due.value=local(Date.now()+600000).slice(0,16)
    const minutes=field('minutes','Notice period','number')
    Object.assign(minutes,{min:1,max:1440,value:10})
    minutes.parentElement.append('minutes')
    const discord=field('discord','Send Discord announcements','checkbox')
    const players=field('players','Notify online players','checkbox')
    discord.checked=players.checked=true
    const backup=field('backup','Check for a game backup after shutdown','checkbox')
    node(left,'small','','ECC only checks for a fresh Hytale world ZIP. Configure backups in Hytale. Install server updates manually outside this plan.')
    node(left,'small','warn','Missing, unreadable or unrecognized archives require review.')
    const timing=entry(right,'01　Preflight & announcements','Check the running server and send selected notices.')
    entry(right,'02　Graceful shutdown','Use the game’s save and shutdown policy.','')
    entry(right,'03　Verify and restart','Wait for joinability before reporting success.','')
    node(right,'p','','Keep ECC open. Interrupted actions require review.')
    const issue=node(right,'small','warn')
    const review=button(right,'Review maintenance',null,'primary')
    review.type='submit'
    let previous
    function sync(){
      const rows=eligible(),key=JSON.stringify(rows.map(p=>[p.prefix,p.profile]))
      if(previous!==key){
        const old=prefix.value
        prefix.replaceChildren()
        if(!rows.length||previous!==undefined&&old&&!rows.some(p=>p.prefix===old)&&old!=='*')
          prefix.add(new Option(rows.length?'Choose a running server':'No eligible servers',''))
        for(const p of rows)prefix.add(new Option(profileLabel(p),p.prefix))
        if(rows.length)prefix.add(new Option('All running servers ('+rows.length+')','*'))
        if(old&&[...prefix.options].some(o=>o.value===old))prefix.value=old
        previous=key
      }
      const chosen=selected(prefix.value),hy=chosen.length>0&&chosen.every(p=>p.id==='hy')
      backup.disabled=!hy
      if(!hy)backup.checked=false
      timing.textContent=minutes.value+' min'
      issue.textContent=blocked()?'Resolve server recovery or connectivity before scheduling.':
        !chosen.length?'Choose a running server managed by ECC.':
        prefix.value==='*'&&profiles().some(p=>(p.online||p.unknown||p.launcherPending)&&!chosen.includes(p))?
          'Wait for all running servers to report a stable identity.':''
      review.disabled=!!issue.textContent
    }
    updateForm=sync
    prefix.onchange=minutes.oninput=sync
    sync()
    form.onsubmit=e=>{
      e.preventDefault()
      sync()
      const time=new Date(due.value).getTime()
      if(review.disabled||dialog)return
      if(!Number.isFinite(time)||local(time).slice(0,16)!==due.value||time<Date.now()-60000||time>Date.now()+365*86400000){
        issue.textContent='Choose a valid local start time within the next year.'
        due.focus()
        return
      }
      confirmAction('Schedule',{prefix:prefix.value,due:time,minutes:minutes.valueAsNumber,
        discord:discord.checked,players:players.checked,backup:backup.checked,targets:targets(prefix.value)})
    }
  }
  function progress(p){
    const review=p.status==='Review',finished=terminal(p)
    const top=box(view),row=node(top,'div','p12-row')
    node(row,'h3','',title(p)+' · Maintenance')
    const status=node(row,'strong','push'+(review?' warn':''))
    status.dataset.status=p.status
    status.textContent=review?'Review required':p.status==='Scheduled'?'Scheduled · '+date.format(p.due):p.status
    if(p.status==='Countdown'){
      clock=()=>{
        const seconds=Math.max(0,Math.ceil((p.waitUntil-Date.now())/1000))
        status.textContent='Countdown · '+String(Math.floor(seconds/60)).padStart(2,'0')+':'+String(seconds%60).padStart(2,'0')
      }
      clock()
    }
    const bar=node(top,'progress')
    bar.max=p.total
    bar.value=p.completed
    bar.setAttribute('aria-label','Confirmed maintenance steps')
    node(top,'p','',p.message)
    if(p.noSaveCommand?.length)node(top,'small','warn','No separate save command for '+p.noSaveCommand.join(', ')+'. Saving depends on the game.')
    if((review||p.status==='Recovered'||p.status==='Cancelling')&&p.confirmedStops){
      node(top,'p','','Confirmed stops · '+p.targets.slice(0,p.confirmedStops).join(', '))
      if(p.confirmedStarts)node(top,'p','','Confirmed launches · '+p.targets.slice(0,p.confirmedStarts).join(', '))
      if(p.confirmedStarts<p.confirmedStops)node(top,'p','warn','No confirmed restart · '+p.targets.slice(p.confirmedStarts,p.confirmedStops).join(', ')+'. Check current status before starting anything.')
    }
    if(review)node(top,'small','warn','Automatic schedules and server monitoring actions are paused. Check the affected servers before acknowledging recovery.')
    const rows=box(view,'Run progress')
    const groups=[
      ['Preflight and notices',[p.discord&&'Discord',p.players&&'Player messages'].filter(Boolean).join(' · ')||'Check ownership',1+Number(p.discord)+Number(p.players)],
      ['Graceful shutdown','Game save policy applies',2],
      // Keep historical receipts aligned with the original step count.
      ['Verify and restart',[p.backup&&'Backup check',p.update&&'Legacy update','Confirm joinability',p.discord&&'Discord completion'].filter(Boolean).join(' · '),3+Number(p.backup)+Number(!!p.update)+Number(p.discord)]
    ]
    let end=0
    for(const [label,detail,steps] of groups){
      const current=p.completed>=end
      end+=steps*p.targets.length
      const done=p.completed>=end
      const paused=review||finished
      const state=done?'Complete':current&&review?'Unconfirmed':paused?'Paused':
        current&&p.status!=='Scheduled'&&p.status!=='Countdown'?'In progress':'Waiting'
      entry(rows,label,detail,state,done?'good':review&&current?'warn':'')
    }
    const step=stepLabel(p.step)
    node(rows,'small','',p.completed+' of '+p.total+' steps confirmed'+(finished||!step?'':' · '+step+(p.current?' ['+p.current+']':'')))
    const actions=node(rows,'div','p12-row')
    node(actions,'small','','Completed steps cannot be undone.')
    if(finished)button(actions,'Schedule maintenance',()=>{formFor=p.id;render()},'push primary')
    else if(p.status!=='Cancelling')button(actions,review?'Review recovery':'Cancel maintenance',
      ()=>confirmAction(review?'Recover':'Cancel',p),'push')
  }
  function render(){
    const showForm=!plan||terminal(plan)&&formFor===plan.id
    const key=showForm?'form':JSON.stringify(plan)
    if(rendered===key){updateForm?.();clock?.();return}
    rendered=key
    updateForm=clock=null
    view.replaceChildren()
    if(showForm)schedule()
    else progress(plan)
  }
  function confirmAction(op,p){
    if(dialog||writing)return
    const scheduling=op==='Schedule',recovering=op==='Recover'
    const d=dialog=modal(scheduling?'Review maintenance':recovering?'Review recovery':'Cancel maintenance?')
    const remove=d.onclose
    d.onclose=()=>{dialog=null;remove()}
    d.oncancel=e=>{if(writing)e.preventDefault()}
    const form=node(d,'form','eo-review')
    node(form,'strong','',scheduling?selected(p.prefix).map(profileLabel).join(', '):title(p))
    if(scheduling){
      node(form,'p','',date.format(p.due)+' local · '+p.minutes+' min countdown')
      node(form,'p','',[p.discord&&'Discord announcements',p.players&&'Player notices','Graceful shutdown',
        p.backup&&'Check Hytale world ZIP','Verify, restart and wait for joinability'].filter(Boolean).join(' · '))
      node(form,'p','eo-warning','Players will be disconnected. Saves depend on game support. Keep ECC open until the run finishes.')
    }else if(recovering){
      node(form,'p','',stepLabel(p.step)+' '+p.current+' · '+p.message)
      node(form,'p','eo-warning','Check server processes, saves, backups and notices. Acknowledging closes this plan without replaying any step. Other automatic schedules and recovery actions may resume immediately.')
      const label=node(form,'label')
      Object.assign(node(label,'input'),{type:'checkbox',name:'reviewed',required:true})
      label.append(' I have checked the affected servers and step outcomes.')
    }else node(form,'p','eo-warning','Stop further work after the current action settles. Completed actions remain in effect. Servers may stay offline.')
    const error=node(form,'output'),actions=node(form,'div','eo-controls')
    const back=button(actions,'Back',()=>d.close())
    const submit=button(actions,scheduling?'Schedule maintenance':recovering?'Acknowledge review':'Confirm cancellation',null,'primary')
    submit.type='submit'
    form.onsubmit=async e=>{
      e.preventDefault()
      if(writing||submit.disabled)return
      const stale=scheduling?blocked()||plan&&!terminal(plan)||p.due<Date.now()-60000||JSON.stringify(targets(p.prefix))!==JSON.stringify(p.targets):
        plan?.id!==p.id||(recovering?plan.status!=='Review':terminal(plan)||plan.status==='Review')
      if(stale||failed){
        error.textContent='The reviewed state is no longer current. Go back and review again.'
        submit.disabled=true
        return
      }
      const start=performance.now()
      writing=true
      epoch++
      submit.disabled=back.disabled=true
      error.textContent='Waiting for ECC…'
      log('DEBUG','Submitting the reviewed maintenance action '+op)
      try{
        const next=await window.planningRequest(op,scheduling?p:{id:p.id})
        if(!next?.id)throw Error('No maintenance receipt. Check server status.')
        plan=next
        notice.textContent=''
        render()
        log('CONTEXT','Maintenance action confirmed by the desktop. '+op)
        d.close()
      }catch(err){
        error.textContent=err.message||'No confirmation received. Go back and check the current plan.'
        log('CONTEXT','ECC could not confirm the maintenance result. The review stays open and earlier steps may still be in effect.');log('ERROR','Maintenance action '+op+' could not be confirmed. Check server state and the latest plan before retrying.')
        back.disabled=false
      }finally{
        writing=false
        log('PERF','Maintenance confirmation',performance.now()-start)
      }
    }
    d.showModal()
    back.focus()
  }
  async function poll(){
    if(loading||writing||!visible())return
    const stamp=epoch
    loading=true
    try{
      const next=await window.planningRequest('List',{})
      if(stamp!==epoch||!visible())return
      if(next!==null&&!next?.id)throw Error('Missing maintenance status.')
      plan=next
      failed=false
      notice.textContent=''
      render()
    }catch{
      if(stamp!==epoch)return
      if(!failed)log('ERROR','Maintenance status is unavailable. Retaining the last confirmed view.')
      failed=true
      notice.textContent='Cannot refresh maintenance. The last status may be outdated. Retrying…'
    }finally{loading=false}
  }
  function close(){
    clearInterval(timer)
    page.hidden=true
    epoch++
  }
  function open(){
    clearInterval(timer)
    page.hidden=false
    if(!rendered)notice.textContent='Reading maintenance status…'
    let tick=0
    timer=setInterval(()=>{
      if(!visible())return close()
      clock?.()
      if(++tick%2===0)poll()
    },1000)
    return poll()
  }
  return {open,close,writing:()=>writing}
}
;globalThis.eccScriptTrace?.('finish','maintenance.js')
