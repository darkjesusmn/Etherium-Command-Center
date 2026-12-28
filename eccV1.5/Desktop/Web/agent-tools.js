'use strict'
;globalThis.eccScriptTrace?.('start','agent-tools.js')
window.eccAgentTools=(()=>{
  const audit=[]
  const tasks=new Map([['EnableAutoRestart','Enable automatic restarts'],['DisableAutoRestart','Disable automatic restarts'],['ScheduleRestart','Schedule one restart in 30 minutes'],['DiscordNotice','Send a maintenance review notice']])
  let draft=null
  tasks.set('EnablePvp','Enable Minecraft PvP')
  tasks.set('DisablePvp','Disable Minecraft PvP')
  tasks.set('EnableForceGamemode','Force the default game mode on join')
  tasks.set('DisableForceGamemode','Keep the player’s game mode on join')
  tasks.set('EnableMod','Enable installed Zomboid mod')
  tasks.set('DisableMod','Disable installed Zomboid mod')
  tasks.set('EnableFlight','Set allow-flight to true')
  tasks.set('DisableFlight','Set allow-flight to false')
  tasks.set('EnableNether','Allow Nether travel')
  tasks.set('DisableNether','Disable Nether travel')
  for(const [key,label] of [['Hytale','Hytale'],['Spt','SPT server']]){
    tasks.set('Enable'+key+'Mod','Enable installed '+label+' mod')
    tasks.set('Disable'+key+'Mod','Disable installed '+label+' mod')
  }
  let files=null,activity=null,replay=null
  let tool='',handoff='',nextPoll=0
  let root,agent,pane,observer,grant,proposal,snapshot,analysis,notice='',busy='',tab='Permissions',share='',generation=0,timer
  const el=(parent,tag,text,cls)=>{
    const n=document.createElement(tag)
    if(text!=null)n.textContent=text
    if(cls)n.className=cls
    parent.append(n)
    return n
  }
  function reset(){
    clearInterval(timer)
    generation++
    grant=proposal=snapshot=null
    tool=handoff=''
    draft=null
    files=null
    activity=null
    replay=null
    busy=share=analysis=notice=''
    tab='Permissions'
  }
  function record(event,prefix){
    notice=event
    audit.unshift([new Date().toLocaleTimeString(),[agent.name,prefix,event].filter(Boolean).join(' · ')])
    if(audit.length>60)audit.pop()
  }
  function tick(){
    const now=Date.now()
    if(grant&&now>=grant.until&&!busy){
      const key=grant.prefix
      reset()
      record('Session expired',key)
      paint()
    }else if(proposal){
      if(proposal.watching&&!busy&&now>=nextPoll&&now<proposal.until){
        run('CheckStop',{id:proposal.id})
        return
      }
      const seconds=Math.ceil((proposal.until-now)/1000)
      if(seconds<=0&&!busy){
        proposal=null
        record('Approval expired. Request a new preview.',grant.prefix)
        paint()
      }else{
        const clock=pane.querySelector('#at-clock')
        if(clock)clock.textContent=Math.max(0,seconds)+' seconds left'
      }
    }
  }
  async function run(op,data={}){
    if(busy&&op!=='DisableTools')return
    if(op==='ApproveStop'&&(!proposal||Date.now()>=proposal.until)){tick();return}
    const prefix=data.prefix||grant?.prefix
    const token=++generation
    const start=Date.now()
    busy=op
    if(op==='InspectRecording')replay=null
    // Keep the reader's position and selected action during a local refresh.
    // Disable only pane controls. Emergency revocation lives outside the pane.
    const refresh=op==='Inspect'&&tab==='Observer'&&snapshot&&!proposal&&!share&&!analysis&&!handoff&&pane?.querySelector('.at-actions [role=status]')
    const previous=refresh&&snapshot
    const locked=refresh?[...pane.querySelectorAll('button:enabled,select:enabled,input:enabled')]:[]
    share=notice=''
    if(refresh){
      for(const control of locked)control.disabled=true
      refresh.textContent='Inspect in progress…'
    }else paint()
    try{
      const result=await window.agentRequest(op,{provider:agent.provider,prefix,...data})
      if(token!==generation)return
      const status=result.status
      if(op==='DisableTools'&&['revoked','already-running'].includes(status)){
        reset()
        tab='Audit'
        record(status==='revoked'?'Agent tools disabled':'Disabled. A stop is already running. Check Operations.',prefix)
      }else if(op==='GrantTools'&&status==='granted'){
        grant={...result,until:start+result.minutes*60000}
        tab='Observer'
        record(result.role+' access granted',prefix)
        timer=setInterval(tick,1000)
      }else if(op==='ReviewTask'&&status==='pending'){
        proposal={...result,task:true,name:files?.items.find(item=>item.destination===result.destination)?.name,until:Date.now()+result.expiresInSeconds*1000}
        files=null
        tab='Requests'
        record('Review required. Nothing applied.',prefix)
      }else if(op==='ReviewTask'&&status==='hold'||op==='DismissTask'&&status==='cancelled'){
        proposal=null
        tab='Audit'
        record('No action taken',prefix)
      }else if(op==='ApproveTask'&&status==='authorized'&&proposal?.task&&result.id===proposal.id&&result.prefix===prefix&&
        result.kind===proposal.kind&&result.destination===proposal.destination&&Date.now()<proposal.until){
        proposal=null
        const began=performance.now()
        const context='DesktopOwner · '+agent.provider+' · '+prefix+' · '+result.kind+' · '+result.id
        try{
          window.eccDiagnostic('DEBUG','Agent tools','Applying approved action · '+context)
          await window.applyAgentReceipt(result,()=>generation===token)
          window.eccDiagnostic('CONTEXT','Agent tools','Desktop confirmed · '+context)
        }catch(error){
          window.eccDiagnostic('CONTEXT','Agent tools','The approval was consumed. The action may have started, but ECC did not confirm its result.');window.eccDiagnostic('ERROR','Agent tools','Result unconfirmed. Check the affected tool before requesting another review · '+context)
          throw error
        }finally{window.eccDiagnostic('PERF','Agent tools','Desktop action · '+context,performance.now()-began)}
        if(token!==generation)return
        tab='Audit'
        record(tasks.get(result.kind)+' · Confirmed',prefix)
      }else if(op==='PreviewUpdate'&&status==='pending'){
        proposal={...result,update:true,until:start+result.expiresInSeconds*1000}
        tab='Requests'
        record('Hytale update ready for review',prefix)
      }else if(['CancelUpdate','ApproveUpdate'].includes(op)&&['cancelled','confirmed','cancelling'].includes(status)){
        proposal=null
        tab='Audit'
        record(status==='confirmed'?'Installation verified. Server remains offline.':status==='cancelling'?'Cancellation requested. Check the installation.':'Update cancelled',prefix)
      }else if(op==='InspectRecording'&&status==='observed'&&grant?.canReadRecording){
        replay=result
        tab='Observer'
        record('Inspected '+result.frames.length+' local REC samples',prefix)
      }else if(op==='InspectActivity'&&status==='observed'&&result.activity?.page===data.page){
        activity=result.activity
        tab='Observer'
        record('Local activity page '+activity.page,prefix)
      }else if(op==='RefreshPlayers'){
        snapshot=analysis=null
        record(status==='observed'?'Confirmed players · '+result.players:'Roster not yet confirmed. Refresh again.',prefix)
      }else if(['StopWhenEmpty','CheckStop'].includes(op)&&status==='waiting'){
        proposal={...result,watching:true,until:proposal?.until??start+result.expiresInSeconds*1000}
        nextPoll=Date.now()+5000
        if(op==='StopWhenEmpty'){
          tab='Requests'
          record('Watching for last player departure',prefix)
        }
      }else if(['Inspect','Analyze','ReviewStop','ReviewAction'].includes(op)&&['observed','analyzed','pending','hold'].includes(status)){
        handoff=op==='ReviewAction'?data.tool:''
        snapshot=result.snapshot
        analysis=status==='analyzed'?String(result.text).slice(0,8000):''
        if(status==='pending'){
          proposal={...result,until:Date.now()+result.expiresInSeconds*1000}
          tab='Requests'
          record('Stop proposed. Nothing sent to the server.',prefix)
        }else{
          tab='Observer'
          record(status==='hold'?'Provider recommends holding. No stop proposed.':status==='observed'?'Local snapshot refreshed':'Summary analyzed',prefix)
        }
      }else if(['ApproveStop','CheckStop','CancelStop'].includes(op)&&['confirmed','unconfirmed','cancelled'].includes(status)){
        proposal=snapshot=null
        analysis=''
        tab='Audit'
        record({confirmed:'Shutdown confirmed',unconfirmed:'Shutdown unconfirmed. Check Operations.',cancelled:'Stop denied'}[status],prefix)
      }else throw Error('Unexpected tool receipt')
    }catch{
      if(token!==generation)return
      if(op==='InspectRecording'){
        record('REC unavailable. Wait for recording or export to finish, check access and retry from newest.',prefix)
        return
      }
      if(op.endsWith('Task')){
        proposal=null
        tab='Audit'
        record('Action unconfirmed. Check the affected tool before requesting another review.',prefix)
        return
      }
      if(op.endsWith('Update')){
        proposal=null
        tab='Audit'
        record('Update unconfirmed. Check Hytale Manager, downloader login, files and backups before reviewing a retry.',prefix)
        return
      }
      if(op==='CheckStop'){
        proposal=null
        record('Monitoring interrupted. Disable tools and check Operations before retrying.',prefix)
        return
      }
      if(op==='ApproveStop'||op==='CancelStop')proposal=null
      record(op==='DisableTools'?'Disable unconfirmed. Retry immediately.':op==='ApproveStop'?'Stop outcome unknown. Check Operations.':op+' failed. Check access and connection settings.',prefix)
    }finally{
      if(token===generation)busy=''
      if(pane?.isConnected&&!root.hidden){
        if(token===generation&&refresh?.isConnected&&Date.now()<grant.until&&tab==='Observer'&&
            JSON.stringify(previous)===JSON.stringify(snapshot)){
          for(const control of locked)control.disabled=false
          refresh.textContent=notice
        }else paint()
      }
    }
  }
  function paint(){
    const bar=pane.querySelector('.ea-bar')
    const body=pane.querySelector('.at-review')
    const actions=pane.querySelector('.at-actions')
    const locked=!!(grant||busy)
    for(const b of root.querySelectorAll('.ea-provider,.ea-modes button'))b.disabled=locked
    root.querySelector('.ea-title small').textContent=grant?grant.role+' · '+grant.prefix:'No ECC server access'
    root.querySelector('#at-disable').disabled=busy==='DisableTools'
    bar.replaceChildren()
    body.replaceChildren()
    actions.replaceChildren()
    body.scrollTop=0
    function button(parent,id,label,fn,disabled=false,cls){
      const b=el(parent,'button',label,cls)
      b.id='at-'+id
      b.disabled=!!busy||disabled
      b.onclick=fn
      return b
    }
    const line=(label,value)=>{
      const row=el(body,'div',null,'at-line')
      el(row,'b',label)
      if(value!=null)el(row,'span',value)
      return row
    }
    const title=text=>el(body,'h3',text)
    const note=text=>el(body,'p',text)
    const go=(id,label,fn,disabled=false)=>button(actions,id,label,fn,disabled,'at-go')
    el(bar,'strong',agent.name+' / Local desktop')
    for(const name of ['Observer','Permissions','Requests','Audit']){
      const b=button(bar,name.toLowerCase(),name,()=>{share='';tab=name;paint()})
      b.setAttribute('aria-pressed',String(tab===name&&!share))
    }
    el(actions,'span',busy?busy+' in progress…':notice||'Local desktop only').setAttribute('role','status')
    if(share==='StopWhenEmpty'){
      title('Stop '+grant.prefix+' after the last player leaves?')
      note('For five minutes ECC will check for players, then stop automatically after a confirmed transition from occupied to empty. Keep AI Agents open. Cancel in Requests or disable tools to stop monitoring. No provider call is made.')
      button(actions,'back','Cancel',()=>{share='';paint()})
      go('arm','Authorize once',()=>run(share,{id:crypto.randomUUID().replaceAll('-','')}))
    }else if(share==='ReviewTask'&&grant.canEditFiles){
      title(tasks.get(draft.kind)+'?')
      line('Target',grant.prefix+' · '+files.items.find(item=>item.destination===draft.destination).name)
      note('Only the game and action type go to '+agent.name+'. No mod text, file contents or paths are shared. Approval is separate.')
      button(actions,'back','Cancel',()=>{share='';paint()})
      go('send','Request proposal',()=>run(share,draft))
    }else if(share){
      title('Send a fresh summary to '+agent.name+'?')
      if(share==='ReviewTask')note(tasks.get(draft.kind)+'. The provider receives the action type only with the summary. An additional owner approval is required.')
      if(share==='ReviewAction')note('Review '+tool+' for '+grant.prefix+'. Only you can apply changes inside the tool.')
      note('The configured API receives the selected server summary for '+grant.prefix+' including status, uptime, player count, CPU, memory and log counts. Raw logs and credentials are excluded.')
      note(share==='ReviewStop'?'Ask whether to stop now. A separate approval is required to send a stop.':'The reply is untrusted text. It cannot issue commands.')
      button(actions,'back','Cancel',()=>{share='';paint()})
      go('send','Send summary',()=>run(share,share==='ReviewStop'?{id:crypto.randomUUID().replaceAll('-','')}:share==='ReviewAction'?{tool}:share==='ReviewTask'?draft:{}))
    }else if(tab==='Audit'){
      title('Local user · Session audit')
      note('Latest 60 events on this desktop. No prompts or model replies are stored here.')
      for(const [time,event] of audit)line(time,event)
      if(!audit.length)note('No tool activity yet.')
    }else if(tab==='Permissions'){
      title('Session permissions · '+agent.name)
      note('Choose one profile for 15 minutes. Offline tools require Administrator and explicit permission. Disable tools to change a grant.')
      const select=(label,id,options)=>{
        const s=el(line(label),'select')
        s.id='at-'+id
        s.setAttribute('aria-label',label)
        s.disabled=locked
        for(const [value,text,disabled] of options){
          const opt=new Option(text,value)
          opt.disabled=!!disabled
          s.add(opt)
        }
        return s
      }
      const offlineGames=['hy','mc','pz','spt']
      const prefix=select('Profile','prefix',profiles.filter(p=>(p.online||offlineGames.includes(p.id))&&!p.unknown&&!p.shutdown&&!p.pending&&!p.launcherPending).sort((a,b)=>Number(b.online)-Number(a.online)).map(p=>[p.prefix,p.prefix+' · '+p.profile+(p.online?'':' · Offline')]))
      const role=select('Session role','role',[['Observer','Observer · Read and analyze'],['Assistant','Assistant · Propose actions'],['Operator','Operator · Roster and reviewed stops'],['Autonomous','Autonomous · One-time empty shutdown'],['Administrator','Administrator · Reviewed management']])
      const label=el(line('Action limit'),'label')
      const check=el(label,'input')
      check.type='checkbox'
      check.id='at-allow'
      label.append(' Allow stop proposals and eligible last-player shutdowns')
      if(grant){role.value=grant.role;prefix.value=grant.prefix;check.checked=grant.canPropose}
      const install=el(line('Offline Hytale'),'label')
      const update=el(install,'input')
      update.type='checkbox'
      update.id='at-update'
      update.checked=!!grant?.canUpdate
      install.append(' Allow reviewed server updates')
      const editLabel=el(line('Offline changes'),'label')
      const edit=el(editLabel,'input')
      edit.type='checkbox'
      edit.id='at-files'
      edit.checked=!!grant?.canEditFiles
      editLabel.append(' Review Minecraft settings or installed Zomboid, Hytale or SPT server mods')
      const recLabel=el(line('Host recordings'),'label')
      const rec=el(recLabel,'input')
      rec.type='checkbox'
      rec.id='at-recording'
      rec.checked=!!grant?.canReadRecording
      recLabel.append(' Observer only · Read recorded host CPU and RAM and selected profile disk rates locally')
      const apply=button(actions,'grant','Apply permissions',()=>run('GrantTools',{prefix:prefix.value,role:role.value,allowStop:check.checked,allowUpdate:update.checked,allowFiles:edit.checked,allowRecording:rec.checked}),true,'at-go')
      prefix.onchange=role.onchange=update.onchange=edit.onchange=event=>{
        const p=profiles.find(p=>p.prefix===prefix.value)
        rec.disabled=locked||!p?.online||role.value!=='Observer'
        if(!locked)rec.checked=false
        check.disabled=locked||!p?.online||role.value==='Observer'
        if(!locked&&check.disabled)check.checked=false
        update.disabled=locked||p?.id!=='hy'||p.online||role.value!=='Administrator'
        if(!locked&&update.disabled)update.checked=false
        edit.disabled=locked||!offlineGames.includes(p?.id)||p.online||role.value!=='Administrator'
        if(!locked&&edit.disabled)edit.checked=false
        if(!locked&&update.checked&&edit.checked){
          if(event?.target===edit)update.checked=false
          else edit.checked=false
        }
        apply.disabled=locked||!p||(!p.online&&!update.checked&&!edit.checked)
      }
      role.onchange()
      if(!prefix.value)note('No eligible profile. Reopen Permissions to refresh.')
    }else if(tab==='Requests'){
      if(!proposal){title('No pending request');return}
      if(proposal.task){
        title(tasks.get(proposal.kind)+' · '+grant.prefix+'?')
        if(proposal.name)line('Offline target',proposal.name)
        else if(proposal.kind==='DiscordNotice')note('Channel '+proposal.destination+' · ECC is reviewing maintenance for '+grant.prefix+'. No shutdown has been scheduled by this notice.')
        else note(proposal.kind==='ScheduleRestart'?'One restart will be saved in Operations. Connected players may be disconnected when it runs.':'This change will be saved to the server profile.')
        el(line('Approval'),'span',Math.max(0,Math.ceil((proposal.until-Date.now())/1000))+' seconds left').id='at-clock'
        button(actions,'deny','Cancel',()=>run('DismissTask',{id:proposal.id}))
        go('approve','Apply once',()=>run('ApproveTask',{id:proposal.id}))
        return
      }
      if(proposal.update){
        title('Update Hytale · '+grant.prefix+'?')
        note('Install and verify the server package. The game remains offline. Check the backup and confirm nobody else is updating this profile.')
        el(line('Approval'),'span',Math.max(0,Math.ceil((proposal.until-Date.now())/1000))+' seconds left').id='at-clock'
        button(actions,'deny','Cancel',()=>run('CancelUpdate',{id:proposal.id}))
        go('approve','Install once',()=>run('ApproveUpdate',{id:proposal.id}))
        return
      }
      if(proposal.watching){
        title(grant.prefix+' · Waiting for last player')
        note(proposal.seenPlayers?'Players observed. A confirmed empty roster will trigger shutdown.':'Waiting for a confirmed occupied roster first.')
        el(line('Monitoring'),'span',Math.max(0,Math.ceil((proposal.until-Date.now())/1000))+' seconds left').id='at-clock'
        button(actions,'deny','Cancel watch',()=>run('CancelStop',{id:proposal.id}))
        return
      }
      title('Stop '+proposal.prefix+' now?')
      note('Immediate graceful shutdown for '+agent.name+' · Local user. The provider recommended a stop. Verify the target before approving.')
      line('Process','PID '+proposal.pid+' · Started '+new Date(proposal.started).toLocaleString())
      line('Impact',(snapshot.players??'Unknown')+' players online. Anyone connected may be disconnected. No wait for an empty server.')
      el(line('Approval'),'span',Math.max(0,Math.ceil((proposal.until-Date.now())/1000))+' seconds left').id='at-clock'
      button(actions,'deny','Deny',()=>run('CancelStop',{id:proposal.id}))
      button(actions,'approve','Approve stop once',()=>run('ApproveStop',{id:proposal.id}),false,'at-stop')
    }else if(!grant){
      title('No session access')
      note('Choose a profile in Permissions before reading server status.')
    }else{
      title(grant.prefix+' · '+grant.role)
      if(grant.canEditFiles){
        note('Review existing Minecraft pvp, force-gamemode, allow-flight and allow-nether settings or switch installed Zomboid, Hytale or SPT server mods on or off. Each offline change needs your approval.')
        async function load(page){
          const token=++generation
          busy='Reading profile'
          files=null
          paint()
          try{
            const result=await window.agentFileChoices(grant.prefix,page)
            if(token===generation)files={...result,page}
          }catch{if(token===generation)record('Check offline status, configuration and file access.',grant.prefix)}
          finally{if(token===generation){busy='';paint()}}
        }
        if(files){
          if(!files.items.length)note('No eligible changes on this page.')
          for(const item of files.items)button(line(item.name),item.destination,tasks.get(item.kind),()=>{
            const {destination,revision,kind}=item
            draft={destination,revision,kind}
            share='ReviewTask'
            paint()
          },!!proposal)
          if(files.page>1)button(actions,'prev','Previous',()=>load(files.page-1))
          if(files.more)button(actions,'next','Next',()=>load(files.page+1))
        }
        go('scan','Read offline profile',()=>load(1),!!proposal)
        return
      }
      if(grant.canUpdate){
        const p=profiles.find(p=>p.prefix===grant.prefix)
        note('Review the offline Hytale installation. Approval applies only to the current saved profile. No credentials or files are sent to a model.')
        go('preview','Review update',()=>run('PreviewUpdate',{revision:p.setup.revision,id:crypto.randomUUID().replaceAll('-','')}),!!proposal||!p?.setup?.revision||p.online)
        return
      }
      if(grant.canReadRecording){
        const row=line('Host REC · Local only')
        button(row,'newest','Newest samples',()=>run('InspectRecording'))
        if(replay?.next)button(row,'older','Older samples',()=>run('InspectRecording',{id:replay.next}))
        if(replay){
          note('Newest first · Host CPU and memory · '+grant.prefix+' read / write in MiB/s. Missing values are unknown.')
          if(!replay.frames.length)note('No samples in this segment.')
          for(const f of replay.frames)line(new Date(f.utc).toLocaleString(),(f.cpu??'—')+'% · '+(f.ram??'—')+' GiB · '+(f.read??'—')+' / '+(f.write??'—'))
        }
      }
      const historyRow=line('Local activity')
      const inspectPage=page=>{activity=null;run('InspectActivity',{page})}
      button(historyRow,'activity','Profile queue & host recording health',()=>inspectPage(1),!!proposal)
      if(activity){
        const a=activity
        line('Profile at last check',[a.manual&&'Server control pending',a.editing&&'Profile or tool busy',a.staged&&'Update staged'].filter(Boolean).join(' · ')||'No manual, edit or update reservation')
        const nav=line('History · Page '+a.page)
        if(a.page>1)button(nav,'earlier','Previous',()=>inspectPage(a.page-1),!!proposal)
        if(a.queue?.more||a.moreSessions)button(nav,'later','Next',()=>inspectPage(a.page+1),!!proposal)
        if(!a.queue)note('Schedule history unavailable.')
        else if(!a.queue.history.length)note('No scheduled operations on this page.')
        else for(const item of a.queue.history)line(item.kind,item.status+' · '+new Date(item.time).toLocaleString())
        if(!a.sessions)note('Recording history unavailable.')
        else if(!a.sessions.length)note('No completed recordings on this page.')
        else for(const item of a.sessions)line('Host REC · '+item.outcome,new Date(item.startedUtc).toLocaleString()+' · '+item.written+' samples')
        note('Activity stays on this desktop. Raw recordings and event text can include other profiles and are excluded.')
      }
      if(snapshot){
        const s=snapshot,l=s.logs||{}
        line('Status',s.state+' · '+(s.uptimeSeconds??'—')+' s uptime · Players '+(s.players??'—'))
        line('Performance','CPU '+(s.cpuPercent??'—')+'% · Memory '+(s.ramGiB??'—')+' GiB')
        line('Log counts','Info '+l.info+' · Warnings '+l.warnings+' · Errors '+l.errors+' · Other '+l.other+' · Missing '+l.missing+' · Failed '+l.failed)
        if(s.profile)line('Game', (s.profile.knownGame??'Unknown')+' · Auto-restart '+(s.profile.autoRestart==null?'unknown':s.profile.autoRestart?'on':'off'))
        if(s.recording)line('Recording',s.recording.state??'Unknown')
        for(const item of s.logReview||[])line(item.level,item.logEvent||'Log event')
        if(s.queue){
          line('Schedules',s.queue.enabledSchedules+' enabled · '+s.queue.pausedSchedules+' paused')
          for(const item of s.queue.history||[])line(item.kind,item.status+' · '+new Date(item.time).toLocaleString())
        }
        if(analysis){title('Provider response · Untrusted text');note(analysis)}
      }else note('Inspect locally or review what will be shared before contacting the provider.')
      const profile=profiles.find(p=>p.prefix===grant.prefix)
      if(profile&&grant.role!=='Observer'&&!proposal){
        const row=line('Review a task')
        const pick=el(row,'select')
        pick.setAttribute('aria-label','Tool for review')
        for(const name of [...Object.keys(desktopTools(profile)).filter(n=>['Server Control','Server Commands','Server Manager','Config Editor','Profile Editor','Log Explorer','Minecraft Mods','Hytale Mods','SPT Mods','Mods & Workshop','Hytale Manager'].includes(n)),'Operations','Discord'])el(pick,'option',name)
        if([...pick.options].some(o=>o.value===tool))pick.value=tool
        button(row,'plan','Ask for advice…',()=>{tool=pick.value;share='ReviewAction';paint()})
        if(handoff)button(line('Owner review'),'open','Open '+handoff,()=>{
          if(!grant||Date.now()>=grant.until||!profiles.includes(profile))return tick()
          if(handoff==='Operations')showOperations()
          else if(handoff==='Discord')showDiscord()
          else if(Object.hasOwn(desktopTools(profile),handoff)){switchDesktop(profile);bringTool(handoff)}
        })
        if(['Operator','Autonomous','Administrator'].includes(grant.role)){
          const controls=line('Server actions')
          button(controls,'roster','Refresh players',()=>run('RefreshPlayers'))
          if(grant.canPropose&&grant.role!=='Administrator')button(controls,'watch','Stop when empty…',()=>{share='StopWhenEmpty';paint()})
        }
        if(grant.role==='Administrator'){
          const row=line('Managed changes')
          const select=el(row,'select')
          select.setAttribute('aria-label','Managed action')
          for(const [code,text] of tasks)if(['EnableAutoRestart','DisableAutoRestart','ScheduleRestart','DiscordNotice'].includes(code))el(select,'option',text).value=code
          const channel=el(row,'select')
          channel.setAttribute('aria-label','Discord channel')
          channel.hidden=true
          select.onchange=async()=>{
            channel.hidden=select.value!=='DiscordNotice'
            if(channel.hidden)return
            channel.replaceChildren(new Option('Loading configured channels…',''))
            try{
              const state=await window.discordRequest('Get')
              const s=state.settings
              const routes=s.channels?.length?s.channels:[{id:s.channelId}]
              channel.replaceChildren(new Option('Choose a connected channel',''))
              if(state.connected)for(const c of routes)if(/^\d{15,20}$/.test(c.id))
                channel.add(new Option((state.channelNames?.[c.id]||c.name||'Channel')+' · '+c.id,c.id))
              if(channel.options.length===1)channel.options[0].text='Connect Discord and configure channels first'
            }catch{channel.replaceChildren(new Option('Channels unavailable',''))}
          }
          button(row,'prepare','Request proposal…',()=>{
            if(!channel.hidden&&!/^\d{15,20}$/.test(channel.value)){channel.focus();return}
            draft={kind:select.value,destination:channel.hidden?'':channel.value}
            share='ReviewTask'
            paint()
          })
        }
      }
      go('inspect','Refresh snapshot',()=>run('Inspect'),!!proposal)
      go('analyze','Analyze…',()=>{share='Analyze';paint()},!!proposal)
      if(grant.canPropose)go('review','Review stop…',()=>{share='ReviewStop';paint()},!!proposal)
    }
  }
  return {mount(container,current){
    root=container
    agent=current
    pane=root.querySelector('.ea-pane')
    pane.classList.add('at-tools')
    if(!grant&&!busy)tab='Permissions'
    root.querySelector('.ea-help').remove()
    const disable=el(root.querySelector('.ea-title'),'button','Disable all tools','at-stop at-disable')
    disable.id='at-disable'
    disable.onclick=()=>run('DisableTools')
    pane.querySelector('.ea-note').remove()
    pane.querySelector('.ea-content').remove()
    el(pane,'div',null,'at-review')
    el(pane,'div',null,'at-actions')
    if(!observer){
      // The shell sends Close before hiding this section, including reselecting AI Agents.
      observer=new MutationObserver(changes=>{
        if(changes.some(change=>change.oldValue===null)){
          const key=grant?.prefix
          reset()
          if(key)record('Left AI Agents. Session closed.',key)
        }
      })
      observer.observe(root,{attributes:true,attributeOldValue:true,attributeFilter:['hidden']})
    }
    paint()
  }}
})()
;globalThis.eccScriptTrace?.('finish','agent-tools.js')
