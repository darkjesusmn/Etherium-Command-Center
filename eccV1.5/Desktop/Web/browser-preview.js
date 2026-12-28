'use strict';
;globalThis.eccScriptTrace?.('start','browser-preview.js');
// Chrome uses the same workspaces and rendering as the desktop host. These
// adapters never contact providers, persist credentials or launch processes.
(() => {
  if (nativeProfiles) return
  const badge=document.querySelector('header strong')
  if (badge) {
    badge.textContent='Offline preview'
    badge.dataset.tip='Simulated services only. Settings and chats last until reload. Use dummy credentials.'
  }
  const diagnostic=(level,area,event,ms)=>window.eccDiagnostic?.(level,area,event,ms)
  const changed=(area,action)=>diagnostic('CONTEXT',area,'Simulated '+action+' in this browser session.')
  function measured(area,execute){
    return async(op,payload)=>{
      const started=performance.now()
      diagnostic('DEBUG',area,'Processing a simulated browser request.')
      try{return await execute(op,payload)}
      catch(error){
        diagnostic('CONTEXT',area,'The browser simulation could not confirm the requested action. No real service was contacted.');diagnostic('ERROR',area,'The simulated request failed. Check this browser session and reopen the preview to review its sample data.')
        throw error
      }finally{diagnostic('PERF',area,'Browser simulation completed.',performance.now()-started)}
    }
  }
  const created=Date.now()
  let serial=0
  const id=()=>String(++serial)

  // Mirror the sample conversation already present in Live Logs.
  const main='100000000000000001',alerts='100000000000000002'
  const discord={
    settingsRevision:id(),
    connected:true,hasToken:true,botName:'Patch · Preview',status:'Offline simulation · Use dummy credentials only.',
    settings:{
      channelId:main,commandPrefix:'!',commandsEnabled:false,allowedUsers:[],
      allowedCommands:['status','players'],prefixes:profiles.slice(0,2).map(p=>p.prefix),
      channels:[
        {id:main,name:'server-chat',commands:true,replies:true,notices:false,prefixes:[]},
        {id:alerts,name:'server-alerts',commands:false,replies:false,notices:true,prefixes:[]}
      ],
      aiModel:'',aiInstructions:'',
      replies:[{id:id(),enabled:true,trigger:'server help',match:'exact',response:'Hi {user}! Ask a moderator for access to a server.',cooldown:30,ai:false,channelId:main}]
    },
    messages:[
      {id:id(),channelId:main,author:'MinerFox',text:'Is Survival online?',time:created-95000},
      {id:id(),channelId:main,author:'Patch',text:'Survival is online with 8 players.',own:true,bot:true,time:created-93000}
    ]
  }
  function send({channelId,text,embed},fromLogs=false) {
    if(!discord.connected||!discord.settings.channels.some(r=>r.id===channelId))throw Error('Connect the preview bot and choose a channel first.')
    text=(text||'').trim().replace(/^(?:\[BOT\]\s*)+/i,'')
    if(text.length>1994||(!text&&!embed))throw Error('Enter up to 1,994 characters after [BOT].')
    text=('[BOT] '+text).trim()
    const message={id:id(),channelId,author:'Patch',text,embed,own:true,bot:true,time:Date.now()}
    discord.messages.push(message)
    if(discord.messages.length>200)discord.messages.shift()
    acceptDiscord(discord,fromLogs?[]:[message])
    changed('Discord','message delivery')
  }
  window.eccPreviewSent=text=>send({channelId:window.eccDiscord.channelId(),text},true)
  window.discordRequest=measured('Discord',async(op,payload={})=>{
    if(['Save','Send'].includes(op)&&payload.expectedRevision!==undefined&&payload.expectedRevision!==discord.settingsRevision)
      throw Error('Discord settings changed. Review the current channel and permissions before retrying.')
    switch(op){
      case 'Get': break
      case 'Save':
        if(payload.replyRules===true){
          const updated={...discord.settings,replies:payload.settings.replies,templates:payload.settings.templates}
          if(!Array.isArray(updated.replies)||updated.replies.length>1000||JSON.stringify(updated)!==JSON.stringify(payload.settings)||Object.keys(payload).some(k=>!['settings','replyRules','expectedRevision'].includes(k)))throw Error('Only automated replies can change here.')
          discord.settings=updated
          break
        }
        if(payload.commandPermissions===true){
          const s=discord.settings,next=payload.settings
          const {commandsEnabled,allowedUsers,prefixes,allowedCommands}=next
          const channels=s.channels.map((r,i)=>({...r,commands:next.channels[i].commands}))
          const updated={...s,commandsEnabled,allowedUsers,prefixes,allowedCommands,channels}
          if(JSON.stringify(updated)!==JSON.stringify(next)||Object.keys(payload).some(k=>!['settings','commandPermissions','expectedRevision'].includes(k)))throw Error('Only command permissions can change here.')
          discord.settings=updated
          break
        }
        if(discord.connected&&payload.clearToken&&!payload.token)throw Error('Disconnect before clearing the active bot token.')
        discord.settings=payload.settings
        if(payload.clearToken)discord.hasToken=false
        else if(payload.token)discord.hasToken=true
        break
      case 'Connect':
        if(!discord.hasToken)throw Error('Add a dummy token in Bot Settings to try connecting.')
        discord.connected=true
        break
      case 'Disconnect': discord.connected=false;break
      case 'Send': send(payload);return discord
      default: throw Error('Unknown Discord action.')
    }
    if(op==='Save')discord.settingsRevision=id()
    discord.status=discord.connected?'Offline simulation · Use dummy credentials only.':'Preview bot disconnected · Settings stay in this browser session.'
    acceptDiscord(discord,[])
    changed('Discord','a bot request')
    return discord
  })
  acceptDiscord(discord,[])

  // Show a safe local stand-in for the embedded browser. No iframe, fetch or
  // navigation to a user-supplied address is allowed from the preview.
  const agents=['hermes','local','grok','claude','codex','chatgpt'].map((provider,i)=>({
    provider,status:'Preview',model:provider+'-demo',hasKey:i>=2,
    endpoint:i<2?'http://127.0.0.1:'+(i?11434:8642):'',
    webUrl:i<2?'http://127.0.0.1:'+(i?3000:9119):''
  }))
  let preview
  function openPreview(agent){
    preview?.close()
    const panel=preview=document.createElement('dialog')
    panel.className='edc-dialog'
    const title=document.createElement('h2'),note=document.createElement('p'),close=document.createElement('button')
    title.textContent=(agent.provider==='hermes'?'Hermes':'Local LLM')+' · Interface preview'
    note.textContent='The desktop app opens your configured web interface here. Chrome is in simulation mode and has not contacted this address.'
    close.textContent='Back to chat'
    close.onclick=()=>panel.close()
    panel.onclose=()=>panel.remove()
    panel.append(title,note,close)
    document.body.append(panel)
    panel.showModal()
  }
  window.agentRequest=measured('AI Agents',async(op,payload={})=>{
    if(op==='Close'){preview?.close();return {}}
    if(op==='Get')return {providers:agents}
    const agent=agents.find(a=>a.provider===payload.provider)
    if(!agent)throw Error('Choose an AI provider.')
    let text=''
    switch(op){
      case 'PickApp':agent.appName=agent.provider+' preview.exe';break
      case 'UnlinkApp':agent.appName='';break
      case 'LaunchApp':case 'Website':break
      case 'SaveWebsite':agent.webUrl=payload.webUrl;break
      case 'Save':
        agent.model=payload.model
        agent.endpoint=payload.endpoint
        agent.hasKey=!payload.clearKey&&!!(payload.key||agent.hasKey)
        agent.status=agent.hasKey||agent.endpoint||agent.webUrl?'Preview':'Not configured'
        break
      case 'Open':openPreview(agent);break
      case 'Test':text='Simulated connection test. Use ECC Desktop to verify a real model.';break
      case 'Chat':text='Preview reply · Your message reached the '+agent.provider+' simulator. No data was sent to an AI service.';break
      default:throw Error('Unknown agent action.')
    }
    changed('AI Agents','a provider request')
    return {providers:[agent],text,appName:agent.appName}
  })

  const schedules=profiles.flatMap((p,i)=>['Restart','Stop','Start'].map((kind,j)=>({
    id:id(),version:1,prefix:p.prefix,kind,due:created+(i*12+[60,360,365][j])*60000,
    repeat:j?'Weekly':'Daily',minutes:0,enabled:true
  })))
  const history=profiles.filter(p=>p.online).map(p=>({id:id(),prefix:p.prefix,kind:'Start',
    status:'Succeeded',time:p.started,message:'Simulated server started.'}))
  function run(s,now,scheduled){
    const p=profiles.find(p=>p.prefix===s.prefix)
    const late=scheduled&&now-s.due>120000
    const h={id:s.id,prefix:s.prefix,kind:s.kind,time:now,status:'Succeeded',message:'Completed in simulation.'}
    if(!p){s.enabled=false;h.status='Failed';h.message='Missing profile.'}
    else if(late){h.status='Skipped';h.message='More than two minutes overdue.'}
    else lifecycle(s.kind,p)
    history.unshift(h)
    if(history.length>512)history.pop()
    if(s.repeat==='Once')s.enabled=false
    else if(s.due<=now){
      if(s.repeat==='Interval'){
        const step=s.minutes*60000
        s.due=now+step-(now-s.due)%step
      }else{
        const date=new Date(s.due)
        do date.setDate(date.getDate()+(s.repeat==='Daily'?1:7));while(+date<=now)
        s.due=+date
      }
    }
    s.version++
    changed('Operations','scheduled action')
  }
  // One wakeup for the nearest deadline. Process one item per task so
  // returning to a suspended browser never runs a whole backlog at once.
  let timer
  function arm(){
    clearTimeout(timer)
    let next
    for(const item of schedules)if(item.enabled&&(!next||item.due<next.due))next=item
    if(!next)return
    timer=setTimeout(()=>{
      const now=Date.now()
      if(next.due<=now){
        const start=performance.now()
        diagnostic('DEBUG','Operations','Processing a simulated deadline.')
        try{
          run(next,now,true)
          window.eccOperations.refresh()
        }catch(error){
          diagnostic('ERROR','Operations','Could not complete a simulated deadline.')
          throw error
        }finally{diagnostic('PERF','Operations','Simulated deadline processing.',performance.now()-start)}
      }
      arm()
    },Math.min(2147483647,Math.max(0,next.due-Date.now())))
  }
  window.operationRequest=measured('Operations',async(op,payload={})=>{
    if(op!=='List'){
      const s=schedules.find(row=>row.id===payload.id)
      if(payload.id&&s?.version!==payload.version)throw Error('Schedule changed. Refresh and try again.')
      if(op==='Save'){
        if(s)Object.assign(s,payload,{version:s.version+1})
        else schedules.push({...payload,id:id(),version:1})
      }else if(!s)throw Error('Choose an existing schedule.')
      else if(op==='Delete')schedules.splice(schedules.indexOf(s),1)
      else if(op==='Pause'||op==='Resume'){s.enabled=op==='Resume';s.version++}
      else if(op==='Run')run(s,Date.now(),false)
      else throw Error('Unknown schedule action.')
      arm()
      changed('Operations','a schedule change')
    }
    return structuredClone({schedules,history})
  })
  arm()
})()

;globalThis.eccScriptTrace?.('finish','browser-preview.js');
