'use strict'
;(() => {
  const el=id=>document.getElementById(id)
  const modal=el('confirm'),feed=el('feed'),cards=new Map()
  const actions=['start','stop','restart']
  const title=a=>a[0].toUpperCase()+a.slice(1)
  const number=(v,unit='')=>Number.isFinite(v)?Number(v.toFixed(1))+unit:'—'
  const text=(node,value)=>{if(node.textContent!==value)node.textContent=value}
  const note=(message,error=false)=>{
    el('result').classList.toggle('error',error)
    text(el('result'),message)
  }
  // Fixed-size aggregates travel on the authenticated timing request. Keep
  // free text, tool arguments and exceptions entirely out of the payload.
  const events=new Uint16Array(12)
  const levels=['DEBUG','CONTEXT','ERROR','PERF']
  window.eccDiagnostic=(level,area,message,ms)=>{
    const index=levels.indexOf(level)
    if(account&&index>=0){
      const slot=(area==='Performance'?0:area==='Navigation'?4:8)+index
      if(events[slot]<65535)events[slot]++
    }
    console.debug('[ECC LAN]',level,area,message,Number.isFinite(ms)?Math.round(ms)+' ms':'')
  }
  const trace=(level,message,start)=>window.eccDiagnostic(level,'Browser',message,start===undefined?undefined:performance.now()-start)
  let generation=0,busy='',goodUntil=0,refresh,expire,request,pending,account=''
  const tabs=typeof BroadcastChannel==='function'?new BroadcastChannel('ecc-session'):null
  if(tabs)tabs.onmessage=()=>{
    if(busy==='logout'||busy==='login')return
    disconnect('The account changed in another tab. Reload to check the current session.')
  }
  el('patch').onerror=()=>{el('patch').hidden=true}
  el('host').textContent=location.host
  let cleanup,personalRequest,panelEpoch=0
  const light=matchMedia('(prefers-color-scheme: light)')
  el('motionPreview').onclick=event=>{
    event.currentTarget.setAttribute('aria-pressed',String(window.eccNavigation.toggle()))
  }
  let savedTheme='ECC Original',previewTheme=''
  function palette(theme){
    const root=document.documentElement
    const name=['system','light','dark'].includes(theme)?'':theme||'ECC Original'
    if(name!==(root.dataset.palette||'')){
      if(name)root.dataset.palette=name
      else delete root.dataset.palette
      window.dispatchEvent(new Event('ecc-theme-change'))
    }
    document.body.classList.toggle('light',theme==='light'||(theme==='system'&&light.matches))
  }
  el('theme').onchange=()=>{
    const start=performance.now()
    trace('DEBUG','Previewing the account palette.')
    try{
      previewTheme=el('theme').value
      palette(previewTheme)
      trace('CONTEXT','Preview applied to this tab. Save preferences to keep it.')
    }catch{trace('ERROR','Could not preview the selected palette.')}
    finally{trace('PERF','Applied account palette',start)}
  }
  function appearance({avatar,theme,compact}){
    const icons={user:'👤',fox:'🦊',owl:'🦉',wolf:'🐺',star:'⭐',moon:'🌙'}
    text(el('avatar'),Object.hasOwn(icons,avatar)?icons[avatar]:(avatar||account).slice(0,2).toUpperCase())
    savedTheme=theme||'ECC Original'
    palette(previewTheme||savedTheme)
    document.body.classList.toggle('compact',!!compact)
  }
  function closePanel(){
    previewTheme=''
    palette(savedTheme)
    ++panelEpoch
    personalRequest?.abort()
    cleanup?.()
    cleanup=null
    el('users').replaceChildren()
    el('administration').hidden=true
    el('personalDialog').close()
    el('devices').replaceChildren()
    el('picture').querySelector('[data-custom]')?.remove()
    el('preferences').reset()
    text(el('personalMessage'),'')
  }
  async function accountRequest(op,ip='',extra={}){
    const started=performance.now(),epoch=panelEpoch
    const task=new AbortController()
    personalRequest=task
    const timer=setTimeout(()=>task.abort(),12000)
    trace('DEBUG','Checking account request.')
    try{
      const reply=await fetch('/api/account',{method:'POST',mode:'same-origin',credentials:'same-origin',cache:'no-store',
        redirect:'error',signal:task.signal,headers:{'Content-Type':'application/json'},body:JSON.stringify({...extra,op})})
      if(epoch!==panelEpoch)throw Error('Session changed.')
      if(reply.status===401){disconnect('Session ended. Sign in again.');throw Error('Session ended.')}
      const result=await reply.json()
      if(epoch!==panelEpoch)throw Error('Session changed.')
      if(!reply.ok||!result.ok)throw Error(result.error||'Account request denied.')
      trace('CONTEXT','Account request completed.')
      return {...result.view,profiles:Array.from(cards.values(),c=>({prefix:c.server.prefix,profile:c.server.name}))}
    }finally{
      clearTimeout(timer)
      trace('PERF','Account request',started)
    }
  }
  el('back').onclick=()=>{closePanel();showPage()}
  el('manage').onclick=async()=>{
    closePanel()
    const epoch=panelEpoch
    try{
      const view=await accountRequest('List')
      if(epoch!==panelEpoch||el('manage').hidden)return
      cleanup=window.eccLanUsers(el('users'),accountRequest,view)
      el('administration').hidden=false
      showPage()
    }catch{if(epoch===panelEpoch)note('Could not load permissions. Refresh and check access.',true)}
  }
  function renderPersonal(view){
    previewTheme=''
    appearance(view)
    const picture=el('picture')
    if(!Array.from(picture.options).some(o=>o.value===view.avatar)){
      const custom=new Option(view.avatar,view.avatar)
      custom.dataset.custom=''
      picture.add(custom)
    }
    picture.value=view.avatar
    el('theme').value=view.theme
    el('compact').checked=view.compact
    el('devices').replaceChildren()
    for(const d of view.devices){
      const row=document.createElement('div')
      row.textContent=d.name+' · '+(d.current?'This browser':d.remember?'Remembered':'Temporary')+' · expires '+new Date(d.expires).toLocaleString()
      if(!d.current){
        const forget=document.createElement('button')
        forget.textContent='Forget'
        forget.onclick=()=>personal('Forget',{device:d.id})
        row.append(forget)
      }
      el('devices').append(row)
    }
  }
  async function personal(op,extra){
    const epoch=panelEpoch
    const box=el('personalDialog')
    box.inert=true
    try{
      const view=await accountRequest(op,'',extra)
      if(epoch!==panelEpoch)return
      renderPersonal(view)
      text(el('personalMessage'),op==='Me'?'':'Changes saved.')
      if(!box.open){box.inert=false;box.showModal()}
    }catch{
      if(epoch===panelEpoch){
        trace('ERROR','Account request unconfirmed.')
        const message='Could not confirm changes. Reopen My account to check.'
        if(box.open)text(el('personalMessage'),message)
        else note(message,true)
      }
    }finally{box.inert=false}
  }
  el('personal').onclick=()=>{closePanel();showPage();personal('Me')}
  el('personalDialog').oncancel=e=>{e.preventDefault();closePanel()}
  el('closeAccount').onclick=closePanel
  el('preferences').onsubmit=e=>{
    e.preventDefault()
    personal('Preferences',{avatar:el('picture').value,theme:el('theme').value,compact:el('compact').checked})
  }
  function allowed(s,action){
    return !!account&&s.canControl===true&&(!s.allowed||s.allowed.includes(action))&&busy!=='action'&&!document.hidden&&Date.now()<goodUntil&&!!s.revision&&s['can'+title(action)]===true
  }
  function controls(){
    for(const c of cards.values())for(const a of actions)c[a].disabled=!allowed(c.server,a)
    if(pending)el('apply').disabled=!allowed(pending,pending.action)
  }
  function dismiss(){
    if(el('toolReview').open)el('toolReview').close('cancel')
    if(el('exitDialog').open)el('exitDialog').close()
    if(modal.open)modal.close()
    pending=null
    for(const id of ['question','impact','apply'])text(el(id),'')
  }
  function clearView(){
    inputDelays.length=0
    clearTimeout(refresh);clearTimeout(expire)
    closePanel()
    el('personal').hidden=el('manage').hidden=el('noAccess').hidden=true
    document.body.classList.remove('light','compact')
    palette(savedTheme='ECC Original')
    text(el('avatar'),'')
    goodUntil=0;account=''
    events.fill(0)
    text(el('integrations'),'')
    el('integrations').hidden=true
    window.eccNavigation?.reset()
    el('motionPreview').setAttribute('aria-pressed','false')
    dismiss()
    el('dashboard').hidden=true
    resetDesktop()
    cards.clear();el('servers').replaceChildren()
    for(const id of ['cpu','ram','gpu','running','last','feed','warning'])text(el(id),'')
    note('')
    el('link').classList.remove('live')
    text(el('link'),'Checking session…')
  }
  function disconnect(reason='',uncertain=false){
    generation++
    request?.abort();busy=''
    clearView()
    el('secret').value=el('username').value=''
    el('remember').checked=false
    el('connect').disabled=false
    el('leave').hidden=!uncertain
    el('login').hidden=false
    text(el('link'),uncertain?'Session unconfirmed':'Signed out')
    text(el('failure'),reason)
    trace('CONTEXT','Cleared the browser view.')
  }
  function ask(s,action){
    if(!allowed(s,action))return
    pending={...s,action}
    const name=title(action)
    text(el('question'),name+' '+s.name+' ['+s.prefix+']?')
    text(el('impact'),action==='start'?'This starts the game server on the ECC computer.':
      'Connected players will be disconnected. Players reported online · '+number(s.players)+'.')
    text(el('apply'),name)
    el('apply').className=action
    controls()
    modal.showModal()
  }
  // Workspaces are browser-local. Only the filtered status reply supplies shared data.
  const desks=new Map(), desktop=el('desktop')
  let ownerDevice=null,isOwner=false
  const granted=(prefix,tool)=>isOwner||cards.get(prefix)?.server.tools?.includes(tool)
  const activeTasks=new Set()
  const chatDrafts=new Map(),sending=new Set()
  let logSource='',logRows=[],sourceKey=''
  function renderFeed(){
    const lines=logLines(logSource?logRows.filter(line=>line.source===logSource):logRows)
    if(feed.textContent!==lines){
      text(feed,lines)
      if(el('follow').getAttribute('aria-pressed')==='true')feed.scrollTop=feed.scrollHeight
    }
    const available=ownerDevice&&granted(logSource,'chat')&&cards.get(logSource)?.server.online&&!feed.hidden
    el('gameComposer').hidden=!available
    el('liveText').placeholder='Message players on '+logSource
    el('liveSend').disabled=!available||sending.has(logSource)||!el('liveText').value.trim()
    for(const b of el('logSources').children)b.setAttribute('aria-pressed',String(b.dataset.source===logSource))
  }
  function selectLog(prefix){
    logSource=prefix
    el('liveText').value=chatDrafts.get(prefix)||''
    text(el('delivery'),'')
    renderFeed()
  }
  function updateSources(servers,logs){
    logRows=logs
    const sources=servers.filter(s=>s.online&&s.canLogs).map(s=>s.prefix)
    const signature=JSON.stringify(sources)
    if(signature!==sourceKey){
      sourceKey=signature
      const nav=el('logSources')
      nav.replaceChildren()
      if(sources.length)for(const prefix of ['',...sources]){
        const button=add('button',nav,prefix||'All')
        button.dataset.source=prefix
        button.onclick=()=>selectLog(prefix)
      }
      if(!sources.includes(logSource))selectLog('')
    }
    renderFeed()
  }
  el('liveText').oninput=e=>{
    chatDrafts.set(logSource,e.target.value)
    text(el('delivery'),'')
    el('liveSend').disabled=sending.has(logSource)||!e.target.value.trim()
  }
  el('liveText').onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing)el('liveSend').click()}
  el('liveSend').onclick=async()=>{
    const prefix=logSource,s=cards.get(prefix)?.server,device=ownerDevice
    const value=el('liveText').value.trim()
    if(!value||!device||!s?.online||!s.revision||sending.has(prefix))return
    sending.add(prefix)
    renderFeed()
    text(el('delivery'),'Sending…')
    try{
      await browserTask('game','chat',prefix,{version:s.revision,text:value,confirmed:true})
      if(device!==ownerDevice)return
      if(chatDrafts.get(prefix)?.trim()===value)chatDrafts.delete(prefix)
      if(prefix===logSource){
        el('liveText').value=chatDrafts.get(prefix)||''
        text(el('delivery'),'Sent to server adapter.')
      }
    }catch{
      if(device===ownerDevice&&prefix===logSource)text(el('delivery'),'Delivery uncertain. Check before retrying.')
    }finally{
      if(device===ownerDevice){sending.delete(prefix);renderFeed()}
    }
  }
  el('toolCancel').onclick=()=>el('toolReview').close('cancel')
  el('toolConfirm').onclick=()=>el('toolReview').close('confirm')
  function reviewTool(message){
    const dialog=el('toolReview'),device=ownerDevice
    if(dialog.open||!device||document.hidden)return Promise.resolve(false)
    text(el('toolImpact'),message)
    dialog.returnValue='cancel'
    return new Promise(resolve=>{
      dialog.onclose=()=>{
        text(el('toolImpact'),'')
        resolve(device===ownerDevice&&dialog.returnValue==='confirm'&&!document.hidden)
      }
      dialog.showModal()
    })
  }
  function gameApp(body,app,prefix){
    let state,closed=false,busy=false
    const root=add('div',body)
    root.style.cssText='display:grid;gap:.65rem;min-width:0;overflow-wrap:anywhere;grid-template-columns:minmax(0,1fr)'
    const status=add('div',root)
    status.setAttribute('role','status')
    const button=(parent,label,fn)=>{
      const b=add('button',parent,label)
      b.type='button'
      b.onclick=fn
      return b
    }
    const row=parent=>{
      const node=add('div',parent)
      node.style.cssText='display:flex;flex-wrap:wrap;gap:.4rem;align-items:center'
      return node
    }
    const field=(parent,label,max=96)=>{
      const input=add('input',parent)
      input.placeholder=label
      input.setAttribute('aria-label',label)
      input.maxLength=max
      input.style.cssText='min-width:0;max-width:100%;flex:1 1 10rem;padding:.5rem'
      return input
    }
    async function run(op,args,paint){
      if(closed||busy)return
      busy=root.inert=true
      text(status,'Working…')
      try{
        const result=await browserTask('game',op,prefix,{version:state?.version,...args})
        if(closed)return
        text(status,'')
        paint(result)
      }catch{
        if(!closed)text(status,['command','chat'].includes(op)?'Delivery uncertain. Check desktop output before retrying.':'Unavailable. Refresh and check the server on the desktop.')
      }finally{busy=root.inert=false}
    }
    const bar=row(root),view=add('div',root)
    view.style.cssText=root.style.cssText
    const draft=app==='players'?null:field(document.createElement('div'),app==='chat'?'Message to players':'Game console command',2048)
    const refresh=()=>run('overview',{},data=>{
      state=data
      view.replaceChildren()
      text(status,prefix+(data.online?' · Online':' · Offline or unavailable'))
      const roster=(target,list)=>run('players',{},r=>{
        list.replaceChildren()
        if(r.pending||!r.players.length)add('span',list,r.pending?'Waiting for players. Refresh again shortly.':'No player names returned.')
        for(const name of r.players){
          if(target)button(list,name,()=>{target.value=name})
          else add('div',list,name)
        }
      })
      if(app==='players'){
        const list=add('div',view)
        if(data.online)queueMicrotask(()=>roster(null,list))
        return
      }
      if(app==='tools'){
        add('strong',view,data.tools.filter(x=>!['Players','Server Commands'].includes(x)).join(' · '))
        if(isOwner)add('small',view,'Use Launcher and Mods for managed changes. Local files are selected on the host.')
        const checks=row(view)
        const report=add('div',view)
        const facts=result=>{
          report.replaceChildren()
          for(const line of result.facts)add('p',report,line)
        }
        button(checks,'Verify profile',()=>run('verify',{},facts))
        if(!isOwner)return
        const game=cards.get(prefix)?.server.gameId
        if(game==='pz'||game==='hy'){
          const mode=game==='pz'?'empty':'update'
          async function phone(op,args={}){
            if(closed||busy)return
            busy=root.inert=true
            try{
              let reply=await browserTask('phone',op,prefix,args)
              if(closed)return
              if(op==='review'){
                const accepted=await reviewTool(prefix+' · '+reply.message+'\nApprove within 60 seconds.')
                if(closed)return
                reply=await browserTask('phone',accepted?'approve':'cancel',prefix,{id:reply.id})
              }
              if(closed)return
              report.replaceChildren()
              add('p',report,reply.message)
              if(reply.state==='waiting')button(report,'Cancel pending request',()=>phone('cancel',{id:reply.id}))
              if(['waiting','running'].includes(reply.state))add('p',report,'Check request result again for confirmation.')
            }catch{
              if(!closed)text(report,'Request unconfirmed. Check request result and current server state before retrying.')
            }finally{busy=root.inert=false}
          }
          const revision=cards.get(prefix)?.server.configRevision
          button(checks,game==='pz'?'Stop when empty':'Update Hytale offline',
            ()=>phone('review',{mode,revision})).disabled=!revision||(game==='pz'?!data.online:data.online)
          button(checks,'Check request result',()=>phone('result'))
        }
        if(game==='hy')for(const [action,label] of [['Files','Verify files'],['ServerCheck','Check server update'],
          ['DownloaderVersion','Downloader version'],['DownloaderCheck','Check downloader update'],['CheckMods','Check mod updates']]){
          button(checks,label,async()=>{
            if(action==='CheckMods'){
              if(await reviewTool(prefix+' · Check linked projects and save updated CurseForge metadata?')&&!closed){
                run('hytale',{action,confirmed:true},facts)
              }
            }else run('hytale',{action},facts)
          }).disabled=data.online
        }
        if(game==='spt')for(const action of ['Start','Stop']){
          button(checks,action+' Fika',async()=>{
            if(await reviewTool(action+' the Fika manager for '+prefix+'?'))run('fika',{action,confirmed:true},facts)
          }).disabled=!data.online
        }
        for(const protocol of data.protocols)button(checks,'Check '+protocol,()=>run('check',{protocol},r=>{
          text(status,r.protocol+' check returned · '+r.elapsedMs+' ms')
        })).disabled=!data.online
        if(data.inspect){
          const facts=add('details',view)
          add('summary',facts,'Game inventory')
          const list=add('div',facts)
          facts.ontoggle=()=>{
            if(facts.open&&!list.childElementCount)run('inspect',{},r=>{
              for(const item of r.facts.length?r.facts:['No inventory returned.'])add('div',list,item)
            })
          }
        }
      }
      if(app==='tools')return
      const compose=row(view)
      compose.append(draft)
      const prompt=add('div',view)
      const op=app==='chat'?'chat':'command'
      button(compose,'Review '+op,()=>{
        const value=draft.value.trim()
        if(!value)return text(status,'Enter one line first.')
        prompt.replaceChildren()
        add('strong',prompt,'Send '+op+' to '+prefix+'?')
        const preview=add('pre',prompt,value)
        preview.style.whiteSpace='pre-wrap'
        button(prompt,'Cancel',()=>prompt.replaceChildren())
        button(prompt,'Send',()=>{
          prompt.replaceChildren()
          if(draft.value.trim()!==value)return
          run(op,{text:value,confirmed:true},()=>{
            draft.value=''
            text(status,'Adapter returned. Check server output for execution.')
          })
        })
      }).disabled=!data.online||!data.enabled
      draft.oninput=()=>prompt.replaceChildren()
      if(!data.enabled)add('small',view,'Commands disabled in the saved profile.')
      if(app==='chat')return
      const targets=row(view),target=field(targets,'Target player'),qty=field(targets,'Quantity')
      qty.type='number';qty.min='1';qty.max='99';qty.value='1'
      const names=row(view)
      if(granted(prefix,'players'))button(targets,'Load players',()=>roster(target,names)).disabled=!data.online
      const searchRow=row(view),tab=add('select',searchRow)
      tab.setAttribute('aria-label','Catalog')
      const pageName={items:'Items',vehicles:'Vehicles',modded:'Modded'}[app]||'Commands'
      if(!data.tabs.includes(pageName))return
      add('option',tab,pageName)
      tab.hidden=true
      const search=field(searchRow,'Search catalog'),pages=row(view),items=row(view)
      const load=(offset=0)=>run('catalog',{tab:tab.value,search:search.value,offset},r=>{
        pages.replaceChildren()
        items.replaceChildren()
        button(pages,'Previous',()=>load(offset-60)).disabled=!offset
        add('span',pages,r.total?'Page '+(1+offset/60)+' · '+r.total+' results':'No results')
        button(pages,'Next',()=>load(offset+60)).disabled=offset+60>=r.total
        items.classList.toggle('catalogGrid',tab.value!=='Commands')
        for(const entry of r.entries){
          const pick=button(items,entry.label,()=>{
          const name=target.value.trim()
          if(/["\\\p{Cc};{}]/u.test(name)||!qty.value||!qty.validity.valid)return text(status,'Check player name and quantity (1–99).')
          if(tab.value!=='Commands'&&!name)return text(status,'Enter a player first.')
          const template=entry.command.replaceAll('{quantity}',qty.value)
          draft.value=tab.value==='Commands'?template.replace(/"?(?:\{(?:player|user)\}|<(?:player|username)>)"?/gi,
            m=>!name?m:m.includes('"')||/\s/.test(name)?'"'+name+'"':name):template.replaceAll('{player}',()=>name)
          prompt.replaceChildren()
          draft.focus()
          })
          if(tab.value!=='Commands'&&window.gameImages?.hasArtwork(entry))window.gameImages.icon(pick,entry)
        }
      })
      button(searchRow,'Search',()=>load())
      search.onkeydown=e=>{if(e.key==='Enter')load()}
      tab.onchange=()=>{items.replaceChildren();pages.replaceChildren();load()}
      queueMicrotask(()=>load())
    })
    button(bar,'Refresh',refresh)
    refresh()
    return ()=>{closed=true}
  }

  function socialApp(body,app,prefix){
    const discord=app==='discord',history=new Map(),drafts=new Map()
    const picker=add('select',body),refresh=add('button',body,'Refresh')
    const connection=discord?add('button',body,'Connect bot'):null
    picker.setAttribute('aria-label',discord?'Discord destination':'AI provider')
    const log=add('pre',body),input=add('textarea',body),send=add('button',body,'Send')
    const status=add('p',body)
    status.setAttribute('role','status')
    input.rows=3
    input.maxLength=discord?2000:8000
    input.placeholder=discord?'Write a Discord message':'Each prompt is sent independently'
    input.setAttribute('aria-label',discord?'Discord message':'Prompt')
    let data,id='',pending=false,closed=false
    function controls(){
      picker.disabled=pending||!data?.targets.length
      refresh.disabled=pending
      if(connection){
        connection.disabled=pending||!data
        text(connection,data?.connected?'Disconnect bot':'Connect bot')
      }
      input.disabled=pending||!id
      send.disabled=input.disabled||!input.value.trim()||(discord&&id!=='webhook'&&!data?.connected)
    }
    function show(){
      id=picker.value
      input.value=drafts.get(id)||''
      const rows=discord?data.messages.filter(m=>m.id===id).map(m=>m.time+' '+m.author+'\n'+m.text):history.get(id)||[]
      text(log,rows.join('\n\n')||'No recent messages.')
      log.scrollTop=log.scrollHeight
      text(status,!id?'Configure a destination on the desktop.':discord&&id!=='webhook'&&!data.connected?'Connect the bot on the desktop to send messages.':'')
      controls()
    }
    async function run(post,change){
      if(pending||closed||(post&&send.disabled))return
      pending=true
      controls()
      text(status,post?'Sending…':'Refreshing…')
      try{
        const result=await browserTask('social',change||(post?(discord?'discord-send':'agents-chat'):app+'-list'),prefix,
          change?{confirmed:true}:post?{id,text:input.value}:{})
        if(closed)return
        if(post){
          if(!discord)history.set(id,[...(history.get(id)||[]),'You\n'+input.value,picker.selectedOptions[0].textContent+'\n'+result.text].slice(-24))
          drafts.delete(id)
          show()
          if(discord)text(status,'Sent. Refresh to check recent messages.')
        }else{
          data=result
          picker.replaceChildren()
          for(const t of data.targets)add('option',picker,discord&&t.name!==t.id&&t.id!=='webhook'?t.name+' · '+t.id:t.name).value=t.id
          if(data.targets.some(t=>t.id===id))picker.value=id
          show()
        }
      }catch{if(!closed)text(status,post?'Delivery unconfirmed. Check before retrying.':'Could not refresh. Try again.')}
      finally{pending=false;if(!closed)controls()}
    }
    picker.onchange=show
    if(connection)connection.onclick=async()=>{
      const action=data.connected?'disconnect':'connect'
      if(await reviewTool('Confirm '+action+' for the shared Discord bot? This affects all ECC users.'))run(false,'discord-'+action)
    }
    input.oninput=()=>{drafts.set(id,input.value);controls()}
    input.onkeydown=e=>{if(e.key==='Enter'&&!e.shiftKey&&!e.isComposing){e.preventDefault();run(true)}}
    refresh.onclick=()=>run(false)
    send.onclick=()=>run(true)
    run(false)
    return ()=>{closed=true;history.clear();drafts.clear()}
  }

  function manageApp(body,app,prefix){
    const profile=app==='profile'
    const status=add('p',body),panel=add('div',body,'','configFields')
    status.setAttribute('role','status')
    let busy=false,closed=false
    function button(parent,label,action){
      const b=add('button',parent,label)
      b.type='button';b.onclick=action
      return b
    }
    const reload=button(body,'Reload',()=>load(app))
    function field(form,key,label,value,options){
      const group=add('label',add('div',form),label)
      const select=Array.isArray(options)&&typeof options[0]==='string'
      const input=add(select?'select':'input',group)
      input.name=key
      if(select)for(const option of options)input.add(new Option(option,option))
      else if(Array.isArray(options)){
        input.type='number';input.min=options[0];input.max=options[1];input.step=1
      }else input.type=options
      if(input.type==='checkbox')input.checked=value
      else{input.required=true;input.value=value}
      return input
    }
    async function load(op,args={}){
      if(closed||busy)return
      busy=panel.inert=reload.disabled=true
      status.textContent='Waiting for ECC…'
      try{
        const data=await browserTask('manage',op,prefix,args)
        if(closed)return
        panel.replaceChildren()
        status.textContent=op===app?'':'Saved.'
        if(profile)automation(data)
        else schedules(data)
      }catch{
        status.textContent='Could not confirm. Close any desktop profile editors and reload before retrying.'
      }finally{
        busy=panel.inert=reload.disabled=false
      }
    }
    function automation({revision,settings}){
      add('h3',panel,prefix+' · Automation')
      add('p',panel,'Changes apply on the next launch. Zero disables an idle timer. Review schedules after changing the profile.')
      const form=add('form',panel),inputs=[]
      for(const [key,label,range] of [
        ['boot','Start with ECC'],['auto','Automatic restart'],['retries','Retry limit',[0,50]],
        ['restartDelay','Restart delay (seconds)',[0,300]],['idleFirst','No joins after startup (minutes)',[0,10080]],
        ['idleEmpty','Empty after last departure (minutes)',[0,10080]],['useIntervals','Override global intervals'],
        ['restart','Restart every (minutes)',[1,2147483647]],['save','Save every (minutes)',[1,2147483647]],
        ['warning','Warn before restart (minutes)',[0,1440]]
      ])if(Object.hasOwn(settings,key))inputs.push(field(form,key,label,settings[key],range||'checkbox'))
      add('button',form,'Save profile').type='submit'
      form.onsubmit=async e=>{
        e.preventDefault()
        const changes={}
        for(const input of inputs){
          const value=input.type==='checkbox'?input.checked:input.valueAsNumber
          if(value!==settings[input.name])changes[input.name]=value
        }
        if(!Object.keys(changes).length){status.textContent='No changes.';return}
        if(await reviewTool('Save automation changes for '+prefix+'? Review scheduled operations after saving.'))load('update',{revision,changes})
      }
    }
    function schedules(data){
      const {schedules:rows,profiles:targets}=data
      add('p',panel,'Times shown in your browser’s time zone. Daily and weekly runs follow the ECC computer’s clock. Keep ECC open.')
      if(targets.length)button(panel,'New schedule',()=>edit())
      else add('p',panel,'No saved profiles available.')
      if(!rows.length)add('p',panel,'No schedules yet.')
      for(const s of rows){
        const summary=s.kind+' · '+s.prefix+' · '+new Date(s.due).toLocaleString()+' · '+(s.repeat==='Interval'?'Every '+s.minutes+' min':s.repeat)
        add('p',panel,(s.enabled?'Active · ':'Paused · ')+summary)
        if(targets.length)button(panel,'Edit',()=>edit(s))
        for(const action of [s.enabled?'Pause':'Resume','Delete']){
          button(panel,action,async()=>{
            if(await reviewTool(action+' this schedule?\n'+summary+(action==='Resume'&&s.kind!=='Start'?'\nPlayers may be disconnected.':'')))
              load(action.toLowerCase(),{id:s.id,version:s.version})
          })
        }
      }
      function edit(s){
        panel.replaceChildren()
        const form=add('form',panel)
        const server=field(form,'prefix','Server',s?.prefix??targets[0].prefix,targets.map(p=>p.prefix))
        const kind=field(form,'kind','Operation',s?.kind??'Start',['Start','Stop','Restart'])
        const local=d=>new Date(+d-d.getTimezoneOffset()*60000).toISOString().slice(0,19)
        const due=field(form,'due','First run · browser time',local(new Date(s?.due??Date.now()+300000)),'datetime-local')
        due.step=1
        const repeat=field(form,'repeat','Repeat',s?.repeat??'Once',['Once','Daily','Weekly','Interval'])
        const minutes=field(form,'minutes','Interval (minutes)',s?.minutes||60,[1,525600])
        repeat.onchange=()=>{minutes.disabled=minutes.parentElement.hidden=repeat.value!=='Interval'}
        repeat.onchange()
        add('button',form,'Save and enable').type='submit'
        button(form,'Cancel',()=>{panel.replaceChildren();schedules(data)})
        form.onsubmit=async e=>{
          e.preventDefault()
          const date=new Date(due.value)
          if(!(date>Date.now())||local(date)!==(due.value.length===16?due.value+':00':due.value)){
            status.textContent='Choose a valid future time.';return
          }
          const target=targets.find(p=>p.prefix===server.value)
          const args={prefix:target.prefix,profileRevision:target.revision,kind:kind.value,due:+date,
            repeat:repeat.value,minutes:minutes.disabled?0:minutes.valueAsNumber}
          if(s)Object.assign(args,{id:s.id,version:s.version})
          if(await reviewTool('Enable '+args.kind+' for '+args.prefix+' with the current profile settings?\n'+date.toLocaleString()+' · '+args.repeat+
            (args.minutes?' · '+args.minutes+' min':'')+(args.kind==='Start'?'':'\nPlayers may lose unsaved progress.')))load('save',args)
        }
      }
    }
    load(app)
    return ()=>{closed=true}
  }

  function modsApp(body,app,prefix){
    let state,busy=false,closed=false
    const root=add('div',body)
    root.dataset.mods=prefix
    root.style.cssText='display:grid;gap:.65rem;min-width:0;overflow-wrap:anywhere;grid-template-columns:minmax(0,1fr)'
    const status=add('div',root)
    status.setAttribute('role','status')
    function row(parent){
      const node=add('div',parent)
      node.style.cssText='display:flex;flex-wrap:wrap;gap:.4rem;align-items:center'
      return node
    }
    function button(parent,op,label,fn){
      const b=add('button',parent,label)
      b.type='button'
      b.dataset.modAction=op
      b.onclick=fn
      return b
    }
    const bar=row(root),panel=add('div',root),view=add('div',root)
    panel.style.cssText=view.style.cssText=root.style.cssText
    async function run(op,args,paint,review){
      if(closed||busy)return
      busy=root.inert=true
      let changed=false
      try{
        if(review&&(!await reviewTool(prefix+' · '+review)||closed))return
        text(status,'Working…')
        let result=await browserTask('mods',op,prefix,{version:state?.version,...args,...(review?{confirmed:true}:{})})
        if(closed)return
        let note=''
        if(review){
          changed=true
          note=op==='check'?('Checks failed · '+result.failed):op==='download'?'Downloaded. Preview and install the package in ECC on the server PC.':
            op==='install'&&state.game==='pz'?'Configured. Steam fetches Workshop files on the next start.':'Change applied.'
          result=await browserTask('mods','list',prefix,{page:op==='download'?1:state.page})
          if(closed)return
        }
        text(status,note)
        paint(result)
      }catch{
        if(closed)return
        if(review||op==='list'){view.replaceChildren();panel.replaceChildren();state=null}
        text(status,changed?'Change applied. Refresh to reload the list.':review?'Change unconfirmed. Check desktop output before retrying.':
          'Unavailable. Refresh installed mods and check desktop settings.')
      }finally{busy=root.inert=false}
    }
    const refresh=(page=1)=>run('list',{page},installed)
    const change=(op,args,review)=>run(op,args,installed,review)
    const trust=' Only install trusted code. Check dependencies and game compatibility first.'
    button(bar,'list','Refresh installed',()=>refresh())
    function pages(data,load){
      if(!data.more&&data.page===1)return
      const nav=row(view)
      if(data.page>1)button(nav,'previous','Previous',()=>load(data.page-1))
      add('span',nav,'Page '+data.page)
      if(data.more)button(nav,'next','Next',()=>load(data.page+1))
    }
    function installed(data){
      state=data
      view.replaceChildren()
      panel.replaceChildren()
      const {game,editable}=data
      if(game==='unsupported')return void add('p',panel,'No mod adapter is available for this game.')
      add('strong',panel,prefix+' · '+({mc:'Minecraft',pz:'Project Zomboid',hy:'Hytale',spt:'SPT'})[game])
      if(game==='mc')add('small',panel,'Read-only inventory. Manage these mods on the server PC.')
      else{
        if(!editable)add('small',panel,'Stop the server and refresh before making changes.'+(game==='pz'?' A saved server INI is required.':''))
        if(game==='hy'){
          add('small',panel,'Add new JARs on the desktop. Select an installed mod to link a CurseForge project. Searches and updates use the desktop key.')
          if(editable)button(row(panel),'check','Check updates',()=>change('check',{},'Check all linked projects and save updated CurseForge metadata?'))
        }else add('small',panel,game==='pz'?'Workshop downloads and changes take effect on the next Steam-enabled start.':
          'Only server mods can be toggled here. Preview and install downloads or manage client and headless plugins in ECC on the server PC.')
        const searchBar=row(panel),query=add('input',searchBar)
        query.type='search'
        query.maxLength=100
        query.dataset.modQuery=''
        query.style.cssText='min-width:0;max-width:100%;flex:1 1 10rem;padding:.5rem'
        query.placeholder=game==='pz'?'Steam Workshop name or ID':game==='hy'?'CurseForge project':'Search The Forge'
        query.setAttribute('aria-label',query.placeholder)
        let selected
        const selection=add('small',panel)
        const search=(page=1,q=query.value.trim())=>{
          if(!q)return text(status,'Enter a mod name or ID.')
          if(game==='pz'&&/^[1-9]\d{0,19}$/.test(q))return run('details',{workshopId:q},details)
          run('search',{query:q,page},result=>{
            view.replaceChildren()
            if(!result.items.length)add('small',view,'No matching mods.')
            for(const m of result.items){
              const line=row(view)
              add('strong',line,m.name+' · '+m.id)
              if(game!=='hy')button(line,'details',game==='pz'?'Details':'Releases',()=>run('details',{listing:m.key},details))
              else if(selected)button(line,'link','Link project',()=>change('link',{key:selected.key,listing:m.key},
                'Save '+m.name+' (CurseForge '+m.id+') as the update source for '+selected.name+'? This replaces any existing link.'))
            }
            pages(result,n=>search(n,q))
          })
        }
        button(searchBar,'search','Search',()=>search())
        query.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing){e.preventDefault();search()}}
        if(game==='hy'&&editable){
          const select=add('select',searchBar)
          select.setAttribute('aria-label','Installed mod to link')
          add('option',select,'Browse only').value=''
          const choices=data.items.filter(m=>m.canToggle)
          for(const m of choices)add('option',select,m.name+(m.enabled?' · Enabled':' · Disabled')).value=m.key
          select.onchange=()=>{
            selected=choices.find(m=>m.key===select.value)
            text(selection,selected?'Search for an update source for '+selected.name+'.':'')
            view.replaceChildren()
          }
        }
      }
      if(data.downloads.length){
        add('strong',view,'Downloaded packages')
        for(const d of data.downloads){
          const line=row(view),label=d.name+' · '+d.release+' · SPT '+(d.spt||'compatibility unknown')+' · Forge '+d.modId+' / '+d.versionId
          add('span',line,label)
        }
      }
      add('strong',view,(game==='pz'?'Installed and configured':'Installed')+' · '+data.total)
      for(const m of data.items){
        const line=row(view)
        const label=(m.scope?m.scope+' · ':'')+m.name+(m.modId?' · '+m.modId:'')+(m.workshopId?' · Workshop '+m.workshopId:'')
        add('strong',line,label)
        add('span',line,[m.enabled?'Enabled':'Disabled',m.installed===false?'Files missing':'',m.subscribed?'Subscribed':'',m.release,
          m.projectId?'CurseForge '+m.projectId:'',m.current?'Current':m.failed?'Lookup failed':'',
          Number.isFinite(m.bytes)?(m.bytes/1048576).toFixed(2)+' MiB':''].filter(Boolean).join(' · '))
        if(m.canToggle){
          const action=m.enabled?'Disable':'Enable'
          button(line,action.toLowerCase(),action,()=>change(action.toLowerCase(),{key:m.key},action+' '+label+' on the next start?'+
            (game==='pz'&&m.workshopId?(m.enabled?' Keep the Workshop subscription.':' Include the Workshop subscription.'):'')+(m.enabled?'':trust)))
          if(m.projectId&&!m.current&&!m.failed)button(line,'update','Update',()=>change('update',{key:m.key},
            'Replace '+label+' with the latest JAR from CurseForge project '+m.projectId+'?'+trust))
        }
      }
      pages(data,refresh)
    }
    function details(data){
      view.replaceChildren()
      if(state.game==='spt'){
        const label=data.name+' · Forge '+data.modId
        add('strong',view,label)
        if(!data.releases.length)add('small',view,'No releases available.')
        for(const v of data.releases){
          const line=row(view),release=v.release+' · SPT '+(v.spt||'compatibility unknown')+' · Release '+v.versionId
          add('span',line,release)
          if(state.editable)button(line,'download','Download',()=>change('download',{key:v.key},'Download '+label+' · '+release+' to the server PC? Preview and install it in ECC on that PC.'))
        }
        return
      }
      const label=data.name+' · Workshop '+data.workshopId
      add('strong',view,label)
      for(const warning of data.warnings)add('small',view,warning)
      if(data.missing.length)return void add('p',view,'Add required Workshop items first · '+data.missing.join(', '))
      if(!data.ids.length)return void add('p',view,'No usable mod ID was published. Review the item on the desktop.')
      const choices=data.ids.map(id=>{
        const label=add('label',view),input=add('input',label)
        input.type='checkbox'
        input.checked=data.ids.length===1
        input.value=id
        add('span',label,id)
        return input
      })
      if(state.editable)button(row(view),'install','Add to server',()=>{
        const ids=choices.filter(c=>c.checked).map(c=>c.value)
        if(!ids.length)return text(status,'Choose at least one mod ID.')
        change('install',{key:data.key,ids},'Subscribe to '+label+' and enable '+ids.join(', ')+'? Steam downloads the files on the next start.'+trust)
      })
    }
    refresh()
    return ()=>{closed=true}
  }

  function launchApp(body,app,prefix){
    const status=add('p',body),panel=add('div',body)
    status.setAttribute('role','status')
    const reload=add('button',body,'Reload launcher')
    let closed=false,busy=false,dirty=()=>false
    reload.onclick=async()=>{
      if(!dirty()||await reviewTool('Discard unsaved launcher settings for '+prefix+' and reload?'))load()
    }
    async function load(op='inspect',args={}){
      if(closed||busy)return
      busy=panel.inert=reload.disabled=true
      text(status,'Checking saved launcher…')
      try{
        const view=await browserTask('launcher',op,prefix,args)
        if(closed)return
        panel.replaceChildren()
        paint(view)
        text(status,op==='inspect'?'':'Saved. Review schedules after changing this profile.')
      }catch{
        text(status,'Could not confirm the launcher state. Check the desktop and reload before retrying.')
      }finally{busy=panel.inert=reload.disabled=false}
    }
    function paint({revision,settings,state,forwarding,canApply,canRestore,editable,startupMinimum=1}){
      add('h3',panel,prefix+' · Launcher · '+state)
      const messages={all:'All profile arguments are forwarded.',partial:'Only numbered arguments are forwarded.',
        none:'The original script ignores profile arguments.',direct:'ECC supplies arguments directly.'}
      add('p',panel,messages[forwarding]||'Argument forwarding is unverified.')
      if(state==='Pending'||state==='Changed')add('p',panel,'Apply a managed copy or restore the original before starting.')
      if(state==='Unsupported')add('p',panel,'ECC could not verify a managed copy. Review the launcher on the desktop.')
      if(!editable)add('p',panel,'Read only. Stop the server, close desktop editors, resolve drafts and reload.')
      const buttons=[],inputs=[]
      function action(op,label,impact,cls){
        const b=add('button',panel,label,cls)
        buttons.push(b)
        b.onclick=async()=>{
          if(!dirty()&&await reviewTool(label+' for '+prefix+'?\n'+impact))load(op,{revision,confirmed:true})
        }
      }
      if(canApply)action('apply','Apply managed copy','ECC creates a new copy using saved settings. The original stays unchanged.','launchApply')
      if(canRestore)action('restore','Restore original','ECC selects the original launcher. Previous copies stay on disk.','launchRestore')
      const form=add('form',panel,'','launchSettings')
      add('h3',form,'Profile and startup')
      add('p',form,'Applies on the next launch. Edit paths, credentials and command text on the desktop.')
      function field(key,label,range){
        if(!Object.hasOwn(settings,key))return
        const v=settings[key],group=add('label',form,label)
        const input=add(key==='priority'?'select':'input',group)
        input.name=key
        input.disabled=!editable
        if(key==='priority'){
          for(const option of ['Default','Idle','Below normal','Normal','Above normal','High'])input.add(new Option(option,option))
          if(v==='Realtime'){
            const current=new Option('Realtime · desktop only',v)
            current.disabled=true
            input.add(current)
          }
          input.value=v
        }else if(range){
          input.type='number'
          input.min=range[0];input.max=range[1];input.step=range[2]||1
          input.required=v!=null&&key!=='ram'&&key!=='minRam'
          input.value=v??''
          input.placeholder='Unset'
        }else{
          input.type='checkbox'
          input.checked=v
        }
        inputs.push({key,label,input})
      }
      field('priority','Process priority')
      field('capacity','Player limit',[1,9999])
      field('port','Profile game port',[1,65535])
      field('minRam','Minimum RAM (GiB)',[1,512])
      field('ram','Maximum RAM (GiB)',[1,512])
      if(canApply&&'ram' in settings)add('p',form,'After saving heap changes, apply a new managed copy.')
      field('StartupTimeoutSeconds','Startup timeout (seconds)',[startupMinimum,2147483647])
      add('p',form,'Set a RAM guard to zero to disable it.')
      field('BlockStartIfRamPercentUsed','Block start at RAM used (%)',[0,100,'any'])
      field('BlockStartIfFreeRamBelowGB','Block start below free RAM (GB)',[0,2147483647,'any'])
      add('h3',form,'Monitoring')
      field('monitor','Collect telemetry')
      field('poll','Sample interval (seconds)',[1,300])
      field('cpu','CPU warning (%)',[1,100])
      field('memory','RAM warning (%)',[1,100])
      field('RestPollOnlyWhenRunning','Poll REST only while running')
      field('CaptureOutput','Capture output')
      field('DisableFileTail','Disable file tail')
      add('h3',form,'Safety and shutdown')
      field('backup','Back up before changes')
      field('drain','Wait for players')
      field('SaveWaitSeconds','Wait after saving (seconds)',[0,600])
      field('GracefulStopSeconds','Wait for console exit (seconds)',[10,480])
      const save=add('button',form,'Save profile settings')
      save.type='submit'
      function changes(){
        const patch={},summary=[]
        for(const {input,key,label} of inputs){
          const value=input.type==='checkbox'?input.checked:input.type==='number'&&input.value!==''?input.valueAsNumber:input.value
          if(value!==(settings[key]??'')){
            patch[key]=value
            summary.push(label+' → '+(value===''?'Unset':value===true?'On':value===false?'Off':value))
          }
        }
        return {patch,summary}
      }
      dirty=()=>changes().summary.length>0
      form.oninput=()=>{
        const changed=dirty()
        save.disabled=!editable||!changed
        for(const b of buttons)b.disabled=!editable||changed
      }
      form.oninput()
      form.onsubmit=async e=>{
        e.preventDefault()
        const {patch,summary}=changes(),next={...settings,...patch}
        if(!editable||!summary.length)return
        if(next.ram&&next.minRam>next.ram){text(status,'Minimum RAM exceeds maximum RAM.');return}
        if(await reviewTool('Save profile settings for '+prefix+'?\n'+summary.join('\n')))
          load('update',{revision,changes:patch,confirmed:true})
      }
    }
    load()
    return ()=>{closed=true}
  }


  function integrationApp(body,app,prefix){
    const status=add('div',body),panel=add('div',body)
    status.setAttribute('role','status')
    let busy=false,closed=false,provider='',selectedChannel=''
    const button=(parent,label,fn)=>{
      const b=add('button',parent,label)
      b.type='button';b.onclick=fn
      return b
    }
    const windowFrame=body.closest('.appWindow')
    const canDiscard=()=>!busy&&(!panel.querySelector('.ee-form[data-edited]')||
      reviewTool('Discard this unsaved Discord draft and any selected artwork?'))
    if(windowFrame&&['embeds','replies'].includes(app))windowFrame.canClose=canDiscard
    const reload=button(body,'Reload',async()=>{if(await canDiscard())run(app)})
    function field(parent,label,key,type,value='',limit){
      const group=add('label',parent,label)
      const input=add(type==='select'||type==='textarea'?type:'input',group)
      input.name=key
      if(input.tagName==='INPUT')input.type=type
      if(type==='checkbox')input.checked=!!value
      else input.value=value
      if(limit)input.maxLength=limit
      return input
    }
    const option=(input,label,value)=>{add('option',input,label).value=value}
    const failure=message=>{text(status,message);body.scrollTop=0}
    async function run(op,args={},review=''){
      if(closed||busy)return
      busy=panel.inert=reload.disabled=true
      let receipt=''
      try{
        if(review){
          if(!await reviewTool(review)||closed)return
          text(status,'Waiting for ECC…')
          const result=await browserTask('integration',op,'',{...args,confirmed:true})
          if(closed)return
          if(op==='embed-send'?!result.sent:!result.saved)throw Error()
          receipt=op==='embed-send'?'Embed sent.':'Saved.'
          panel.replaceChildren()
        }
        text(status,receipt+' Refreshing…')
        const data=await browserTask('integration',app,'',{})
        if(closed)return
        panel.replaceChildren()
        text(status,receipt)
        if(app==='providers')providers(data)
        else if(app==='replies')replies(data)
        else editor(data)
        body.scrollTop=0
        return true
      }catch{
        if(!closed)failure(receipt?receipt+' Reload to see the latest settings.':op==='embed-send'?'Delivery unconfirmed. Check Discord before retrying.':
          review?'Save unconfirmed. Review fields and reload to check for changes before retrying.':'Could not refresh. Try again.')
      }finally{busy=panel.inert=reload.disabled=false}
    }
    function providers(data){
      const names={local:'Local LLM',hermes:'Hermes',grok:'Grok',claude:'Claude',codex:'Codex',chatgpt:'ChatGPT'}
      const picker=field(panel,'Provider','provider','select')
      for(const p of data.providers)option(picker,names[p.provider],p.provider)
      if(data.providers.some(p=>p.provider===provider))picker.value=provider
      const form=add('form',panel)
      picker.onchange=()=>{
        form.replaceChildren()
        provider=picker.value
        const p=data.providers.find(p=>p.provider===provider)
        if(!p)return
        const model=field(form,'Model','model','text',p.model,128)
        const local=['hermes','local'].includes(provider)
        const endpoint=local?field(form,'API server','endpoint','text',p.endpoint,128):null
        if(local)add('small',form,'Use localhost or a private IPv4 address. LAN keys require HTTPS. Replace or clear the key when changing servers.')
        const key=field(form,p.hasKey?'API key saved · leave blank to keep':'API key','key','password','',4096)
        key.autocomplete='new-password'
        const clear=p.hasKey?field(form,'Clear saved key','clearKey','checkbox'):null
        if(clear)clear.onchange=()=>{key.disabled=clear.checked;if(clear.checked)key.value=''}
        button(form,'Save provider',()=>form.requestSubmit())
        form.onsubmit=e=>{
          e.preventDefault()
          const address=endpoint?.value.trim()||'',clearKey=!!clear?.checked
          if(p.hasKey&&address!==p.endpoint&&!clearKey&&!key.value)return failure('Changing the API server requires clearing or replacing the saved key.')
          const args={revision:p.revision,provider,model:model.value.trim(),endpoint:address,key:key.value,clearKey}
          run('provider-save',args,'Save '+names[provider]+' for all ECC users?\nModel · '+(args.model||'None')+
            (local?'\nAPI server · '+(address||'None'):'')+'\n'+(clearKey?'Remove the saved key.':args.key?'Store the new key.':'Keep current credentials.'))
        }
      }
      picker.onchange()
    }
    function replies(data){
      window.eccReplies.mount(panel,{
        remote:true,rules:data.rules,targets:data.targets,edit:r=>editor(data,r||{}),
        remove:r=>run('reply-delete',{revision:data.revision,id:r.id},'Permanently delete the automated reply for “'+r.trigger+'”?'),
        save:change=>run('reply-batch',{revision:data.revision,change},'Save the reviewed reply changes to Discord settings?')
      })
    }
    function editor(data,rule){
      panel.replaceChildren()
      body.scrollTop=0
      const form=add('form',panel),manual=!rule
      const channel=field(form,manual?'Destination':'Trigger channel','channelId','select')
      if(!manual)option(channel,'All reply channels','')
      for(const t of data.targets)option(channel,t.name+(t.name===t.id?'':' · '+t.id)+(!manual&&t.replies===false?' · replies off':''),t.id)
      if(rule)channel.value=rule.channelId||''
      else if(data.targets.some(t=>t.id===selectedChannel))channel.value=selectedChannel
      let trigger,match,cooldown,enabled,ai
      if(rule){
        trigger=field(form,'Trigger','trigger','text',rule.trigger,120);trigger.required=true
        field(form,'Category · optional','category','text',rule.category,64)
        field(form,'Allowed role IDs · comma separated, blank for everyone','roleIds','text',(rule.roleIds||[]).join(', '))
        match=field(form,'Match','match','select')
        option(match,'Exact message','exact');option(match,'Contains text','contains')
        match.value=rule.match||'exact'
        cooldown=field(form,'Cooldown in seconds','cooldown','number',rule.cooldown??30)
        cooldown.min=1;cooldown.max=86400;cooldown.required=true
        enabled=field(form,'Enable reply','enabled','checkbox',rule.enabled??true)
        ai=field(form,'Generate with local AI','ai','checkbox',rule.ai)
        add('small',form,data.aiReady?'Local AI receives the triggering message, instructions and expanded fallback.':'Set up the reply model in Bot Settings before enabling AI.')
        add('small',form,'Use {user}, {channel}, {prefix}, {server} or {bot}. AI replies need fallback text.')
      }
      const response=field(form,manual?'Message · optional':'Message or fallback','response','textarea',rule?.response,manual?2000:1800)
      const rich=richEditor(form,rule?.embed,manual,response,data)
      const edited=()=>{form.dataset.edited='true'}
      form.addEventListener('input',edited)
      form.addEventListener('change',edited)
      form.addEventListener('drop',edited)
      form.addEventListener('click',event=>{
        if(event.target.closest('.ee-controls button,.ee-card button:not(.ee-choose)'))edited()
      })
      if(manual&&(!data.connected||!data.targets.length))add('p',form,'Connect the Discord bot and configure a channel to send.')
      const submit=button(form,manual?'Send embed':'Save reply',()=>form.requestSubmit())
      submit.disabled=manual&&(!data.connected||!data.targets.length)
      button(form,'Cancel',()=>{
        text(status,'')
        panel.replaceChildren()
        if(rule)replies(data)
        else editor(data)
        body.scrollTop=0
      })
      form.onsubmit=e=>{
        e.preventDefault()
        if(busy||closed)return
        const issue=rich.validate()
        if(issue)return failure(issue)
        const {revision}=data,channelId=channel.value,message=response.value.trim(),embed=rich.read()
        if(manual&&(!data.connected||!data.targets.some(t=>t.id===channelId)))return failure('Connect Discord and choose an available destination.')
        const target=channel.selectedOptions[0].textContent
        if(manual){
          selectedChannel=channelId
          run('embed-send',{revision,channelId,text:message,embed,...rich.attachments()},'Send this embed to '+target+' now?\n'+(embed.title||message||embed.description).slice(0,200))
          return
        }
        if(!trigger.value.trim()||!message&&(ai.checked||!embed))return failure('Enter a trigger and a message or embed. AI requires fallback text.')
        if(ai.checked&&enabled.checked&&!data.aiReady)return failure('Set up a local model in Bot Settings or disable AI.')
        const draft={id:rule.id||'',channelId,category:form.elements.category.value.trim(),roleIds:rich.roleIds(),trigger:trigger.value.trim(),response:message,match:match.value,cooldown:cooldown.valueAsNumber,enabled:enabled.checked,ai:ai.checked,embed}
        run('reply-save',{revision,rule:draft},'Save the '+(draft.enabled?'enabled':'disabled')+' reply for “'+draft.trigger+'”?\n'+target+(draft.ai?'\nUse local AI.':''))
      }
    }
    function richEditor(form,initial,manual,response,data){
      return window.eccEmbedEditor(form,{initial,manual,response,botName:data.botName,patch:'/patch.png',lan:true,
        prefix:data.commandPrefix,channel:()=>form.elements.channelId.selectedOptions[0]?.textContent||'No destination'})
    }
    run(app)
    return ()=>{closed=true;panel.replaceChildren()}
  }



  async function browserTask(family,op,prefix='',args={}){
    const device=ownerDevice
    if(!device||!account||goodUntil<=Date.now())throw Error('Refresh your session before continuing.')
    const controller=new AbortController(),start=performance.now()
    activeTasks.add(controller)
    const timeout=setTimeout(()=>controller.abort(),96000)
    const label=family+' · '+op
    trace('DEBUG','Requested '+label)
    try{
      const response=await fetch('/api/workspace',{method:'POST',mode:'same-origin',redirect:'error',cache:'no-store',
        signal:controller.signal,headers:{'Content-Type':'application/json'},
        body:JSON.stringify({family,op,prefix:prefix||'',args,id:crypto.randomUUID(),device})})
      if(device!==ownerDevice)throw Error()
      if(response.status===401||response.status===403)disconnect('Access changed. Sign in again.')
      if(!response.ok)throw Error()
      const data=await response.json()
      if(!data.ok||device!==ownerDevice)throw Error()
      trace('CONTEXT',label+' completed.')
      return data.view
    }catch{
      trace('ERROR',label+' unconfirmed.')
      throw Error('Operation unconfirmed. Refresh and check the current state before retrying.')
    }finally{
      activeTasks.delete(controller)
      clearTimeout(timeout)
      trace('PERF',label,start)
    }
  }
  let current='',choosing=location.pathname==='/',overview=location.pathname==='/remote.html',layer=0
  function add(tag,parent,label='',cls=''){
    const node=document.createElement(tag)
    node.className=cls
    node.textContent=label
    parent.append(node)
    return node
  }
  function showPage(){
    const visible=!!account&&el('noAccess').hidden&&el('administration').hidden
    const wasHidden=el('dashboard').hidden
    el('chooser').hidden=!visible||!choosing
    el('dashboard').hidden=!visible||choosing
    if(wasHidden&&visible&&!choosing)layout()
    syncBoard()
    if(wasHidden&&!el('dashboard').hidden)sample()
  }
  function resetDesktop(){
    ownerDevice=null
    isOwner=false
    logRows=[];logSource=sourceKey=''
    chatDrafts.clear();sending.clear()
    el('logSources').replaceChildren()
    el('liveText').value=''
    el('gameComposer').hidden=true
    text(el('delivery'),'')
    for(const request of activeTasks)request.abort()
    for(const button of document.querySelectorAll('[data-owner-view]'))button.hidden=true
    resetViews()
    for(const desk of desks.values()){
      for(const win of desk.apps.values())win.dispose?.()
      desk.nav?.remove()
    }
    desks.clear()
    desktop.replaceChildren()
    current=''
    choosing=location.pathname==='/'
    overview=location.pathname==='/remote.html'
    el('chooser').hidden=true
    text(el('workspaceName'),'Dashboard')
  }
  const clamp=(v,min,max)=>Math.min(max,Math.max(min,v))
  function place(node,x,y,w,h){
    const parent=node.parentNode,W=parent.clientWidth,H=parent.clientHeight
    if(!W||!H)return
    if(w!==undefined){
      w=clamp(w,260,W)
      h=clamp(h,160,H)
      node.style.width=w+'px'
      node.style.height=h+'px'
    }
    node.style.left=clamp(x,0,W-(w||node.offsetWidth))+'px'
    node.style.top=(w?clamp(y,0,H-h):Math.max(0,y))+'px'
  }
  function layout(){
    const desk=desks.get(current)
    if(!desk?.clientWidth)return
    const cols=Math.max(1,Math.floor((desk.clientWidth-8)/98))
    let i=0
    const used=[]
    for(const icon of [...desk.querySelectorAll('.appIcon')].sort((a,b)=>(b.order||0)-(a.order||0))){
      const occupied=(x,y)=>used.some(([a,b])=>Math.abs(a-x)<94&&Math.abs(b-y)<84)
      let x=icon.x,y=icon.y
      if(icon.dataset.moved)x=clamp(x,0,desk.clientWidth-icon.offsetWidth)
      if(!icon.dataset.moved||occupied(x,y)){
        do{x=8+i%cols*98;y=8+Math.floor(i/cols)*88;i++}while(occupied(x,y))
      }
      used.push([x,y])
      place(icon,x,y)
    }
    for(const win of desk.querySelectorAll('.appWindow')){
      if(win.hidden)continue
      if(win.restore)place(win,0,0,desk.clientWidth,desk.clientHeight)
      else place(win,win.offsetLeft,win.offsetTop,win.offsetWidth,win.offsetHeight)
    }
  }
  new ResizeObserver(layout).observe(desktop)
  function movable(handle,node,edge=''){
    let start,moved=false
    const icon=node===handle
    const bounds=()=>[node.offsetLeft,node.offsetTop,node.offsetWidth,node.offsetHeight]
    function move([x,y,w,h],dx,dy,side){
      if(icon){
        node.dataset.moved='true'
        place(node,x+dx,y+dy)
      }else if(!side)place(node,x+dx,y+dy,w,h)
      else{
        if(side.includes('w')){dx=clamp(dx,-x,w-260);x+=dx;w-=dx}
        if(side.includes('n')){dy=clamp(dy,-y,h-160);y+=dy;h-=dy}
        if(side.includes('e'))w=Math.min(w+dx,node.parentNode.clientWidth-x)
        if(side.includes('s'))h=Math.min(h+dy,node.parentNode.clientHeight-y)
        place(node,x,y,w,h)
      }
    }
    handle.onpointerdown=e=>{
      if(!e.isPrimary||e.button!==0||node.restore||(!icon&&e.target.closest('button')))return
      moved=false
      start={id:e.pointerId,x:e.clientX,y:e.clientY,rect:bounds()}
      handle.setPointerCapture(e.pointerId)
    }
    handle.onpointermove=e=>{
      if(start?.id!==e.pointerId)return
      const dx=e.clientX-start.x,dy=e.clientY-start.y
      if(!moved&&Math.hypot(dx,dy)<4)return
      moved=true
      move(start.rect,dx,dy,edge)
    }
    handle.onlostpointercapture=handle.onpointercancel=handle.onpointerup=e=>{
      if(start?.id!==e.pointerId)return
      start=null
      if(icon&&moved)rememberIcon(node)
      if(!icon&&!edge&&moved&&e.type==='pointerup'){
        const desk=node.parentNode,box=desk.getBoundingClientRect()
        const left=e.clientX<=box.left+14,right=e.clientX>=box.right-14
        const top=e.clientY<=box.top+14,bottom=e.clientY>=box.bottom-14
        if((left||right)&&desk.clientWidth>=520){
          const width=Math.floor(desk.clientWidth/2)
          const height=(top||bottom)&&desk.clientHeight>=320?Math.floor(desk.clientHeight/2):desk.clientHeight
          place(node,left?0:desk.clientWidth-width,bottom?desk.clientHeight-height:0,width,height)
        }else if(top)node.querySelector('.maximize').click()
      }
    }
    if(icon)handle.addEventListener('click',e=>{
      if(moved&&e.detail){e.stopImmediatePropagation();moved=false}
    },true)
    handle.onkeydown=e=>{
      if(e.target!==handle||node.restore||!e.key.startsWith('Arrow'))return
      e.preventDefault()
      move(bounds(),({ArrowLeft:-12,ArrowRight:12})[e.key]||0,({ArrowUp:-12,ArrowDown:12})[e.key]||0,e.shiftKey?'se':'')
      if(icon)rememberIcon(node)
    }
  }
  function draft(body){
    const label=add('label',body,'Append a local text file (64 KiB max)')
    const file=add('input',label)
    file.type='file'
    file.accept='.txt,.log,.md,text/plain'
    const field=add('textarea',body)
    field.maxLength=65536
    field.setAttribute('aria-label','Private draft')
    field.placeholder='Private to this tab. Cleared when the session or view is cleared.'
    const message=add('small',body)
    file.onchange=async()=>{
      const item=file.files[0]
      if(!item)return
      file.value=''
      try{
        if(item.size>65536)throw Error()
        const value=await item.text()
        if(!body.isConnected)return
        if(value.includes('\0')||value.length+field.value.length>field.maxLength)throw Error()
        field.value+=value
        text(message,'Appended locally. Nothing was uploaded.')
      }catch{text(message,'Choose a text file that fits the remaining draft space.')}
    }
  }
  function openApp(desk,app,label,icon){
    let win=desk.apps.get(app)
    if(!win){
      win=add('section',desk,'','appWindow')
      desk.apps.set(app,win)
      win.dataset.app=app
      win.setAttribute('aria-label',label)
      const bar=add('div',win,'','windowBar')
      bar.tabIndex=0
      bar.setAttribute('aria-description','Drag to an edge to snap. Arrow keys move. Shift + arrows resize.')
      add('strong',bar,label)
      const body=add('div',win,'','windowBody')
      const minimize=add('button',bar,'−','minimize')
      const maximize=add('button',bar,'□','maximize')
      const close=add('button',bar,'×','closeWindow')
      for(const [button,name] of [[minimize,'Minimize'],[maximize,'Maximize'],[close,'Close']])button.setAttribute('aria-label',name)
      minimize.onclick=()=>{win.hidden=true;syncBoard();icon.focus()}
      close.onclick=async()=>{
        if(win.canClose&&(!await win.canClose()||!win.isConnected))return
        minimize.onclick()
        win.dispose?.()
        if(app==='status')el('servers').append(cards.get(desk.dataset.prefix).row)
        if(app==='draft')desk.draft=body.querySelector('textarea').value
        desk.apps.delete(app)
        win.remove()
      }
      maximize.onclick=()=>{
        if(win.restore){place(win,...win.restore);win.restore=null}
        else{
          win.restore=[win.offsetLeft,win.offsetTop,win.offsetWidth,win.offsetHeight]
          place(win,0,0,desk.clientWidth,desk.clientHeight)
        }
        maximize.setAttribute('aria-label',win.restore?'Restore':'Maximize')
      }
      win.onpointerdown=win.onfocusin=()=>{win.style.zIndex=++layer}
      if(app==='library'){
        minimize.hidden=maximize.hidden=true
        bar.removeAttribute('aria-description')
        text(bar.querySelector('strong'),'Profiles Library')
      }else{
        bar.ondblclick=e=>{if(!e.target.closest('button'))maximize.click()}
        movable(bar,win)
      }
      for(const edge of app==='library'?[]:['n','s','e','w','nw','ne','sw','se']){
        const handle=add('div',win,'','resizeHandle')
        handle.dataset.edge=edge
        movable(handle,win,edge)
      }
      if(app==='draft'){
        draft(body)
        body.querySelector('textarea').value=desk.draft||''
      }else if(['summary','library','performance','operations'].includes(app)){
        mountView(win,body,app,desk.dataset.prefix)
      }else if(ownerDevice&&['discord','agents','profile','schedules','chat','commands','players','tools','items','vehicles','modded','launcher','mods','embeds','replies','providers'].includes(app)){
        body.classList.add('workspaceTool')
        const mount=app==='launcher'?launchApp:app==='mods'?modsApp:['embeds','replies','providers'].includes(app)?integrationApp:
          ['discord','agents'].includes(app)?socialApp:['profile','schedules'].includes(app)?manageApp:gameApp
        const cleanup=mount(body,app,desk.dataset.prefix)
        if(typeof cleanup==='function')win.dispose=cleanup
      }else if(app==='logs'){
        body.classList.add('workspaceTool')
        const search=add('input',body),tabs=add('div',body),pre=add('pre',body)
        search.placeholder='Search recent events'
        search.setAttribute('aria-label',search.placeholder)
        pre.tabIndex=0
        let level='',follow=true
        win.refreshLogs=()=>{
          const term=search.value.trim().toLowerCase()
          const lines=logLines(desk.events.filter(l=>(!level||level===l.level)&&(!term||[l.source,l.text].join(' ').toLowerCase().includes(term))))
          if(pre.textContent!==lines)text(pre,lines)
          if(follow)pre.scrollTop=pre.scrollHeight
        }
        search.oninput=win.refreshLogs
        pre.onscroll=()=>{follow=pre.scrollTop+pre.clientHeight>=pre.scrollHeight-4}
        for(const mode of ['','INFO','WARN','ERROR']){
          const tab=add('button',tabs,mode||'All')
          tab.setAttribute('aria-pressed',String(!mode))
          tab.onclick=()=>{
            level=mode
            for(const item of tabs.querySelectorAll('[aria-pressed]'))item.setAttribute('aria-pressed',String(item===tab))
            win.refreshLogs()
          }
        }
        add('button',tabs,'Latest').onclick=()=>{follow=true;win.refreshLogs()}
        win.refreshLogs()
      }else if(app==='status')body.append(cards.get(desk.dataset.prefix).row)
      else if(app==='config')win.dispose=window.mountLanConfig(body,cards.get(desk.dataset.prefix).server)
      const offset=24*(desk.apps.size-1)
      place(win,116+offset,12+offset,680,Math.min(340,desk.clientHeight*.72))
      if(app==='library'||app==='performance'&&!desk.dataset.prefix&&hostAvailable)maximize.click()
    }
    win.hidden=false
    win.refreshView?.()
    layout()
    syncBoard()
    win.querySelector('.windowBar').focus()
  }
  function rememberIcon(node){
    node.x=node.offsetLeft
    node.y=Math.min(node.offsetTop,node.parentNode.clientHeight)
    node.order=Date.now()
    try{sessionStorage.setItem(node.positionKey,JSON.stringify([node.x,node.y,node.order]))}catch{}
    layout()
  }
  function shortcut(desk,app,label,glyph,prefix=''){
    const icon=add('button',desk,'','appIcon')
    icon.dataset.app=app
    icon.dataset.prefix=prefix
    icon.positionKey=JSON.stringify(['ecc-position',account,desk.dataset.prefix,app,prefix])
    try{
      const saved=JSON.parse(sessionStorage.getItem(icon.positionKey))
      if(Array.isArray(saved)&&saved.length===3&&saved.every(Number.isSafeInteger)&&saved[1]>=0&&saved[1]<10000){
        ;[icon.x,icon.y,icon.order]=saved
        icon.dataset.moved='true'
      }
    }catch{}
    const mark=add('span',icon,glyph)
    mark.setAttribute('aria-hidden','true')
    add('small',icon,label)
    movable(icon,icon)
    icon.onclick=()=>app==='server'?navigate(prefix):openApp(desk,app,label,icon)
    return icon
  }
  function navigate(prefix,compare=false,openingApp=false){
    const library=desks.get('')?.apps.get('library')
    if(library&&(prefix||openingApp))library.hidden=true
    current=prefix
    overview=compare
    desktop.hidden=overview
    el('workspaceShell').hidden=overview
    el('overviewPanel').hidden=!overview
    el('overview').setAttribute('aria-pressed',String(overview))
    el('home').setAttribute('aria-pressed',String(!overview&&!current))
    text(el('workspaceName'),overview?'Server overview':cards.get(current)?.server.name||'Dashboard')
    for(const [key,desk] of desks){
      desk.hidden=key!==current
      if(!desk.hidden&&!overview)for(const win of desk.apps.values())if(!win.hidden)win.refreshView?.()
      desk.nav?.setAttribute('aria-pressed',String(key===current&&!overview))
      if(!key)continue
      const row=cards.get(key).row
      const target=!overview&&desk.apps.get('status')?.querySelector('.windowBody')||el('servers')
      if(row.parentNode!==target)target.append(row)
    }
    if(overview&&el('follow').getAttribute('aria-pressed')==='true')feed.scrollTop=feed.scrollHeight
    layout()
    syncBoard()
    const desk=desks.get(current)
    if(!openingApp&&!overview&&desk)window.eccNavigation?.select(desk.nav||el('home'),desk)
  }
  function newDesk(prefix){
    const desk=add('section',desktop,'','desk')
    desks.set(prefix,desk)
    desk.dataset.prefix=prefix
    desk.apps=new Map()
    if(prefix){
      const id=cards.get(prefix).server.gameId
      const scene=add('div',desk,'','scene')
      scene.setAttribute('aria-hidden','true')
      if(id==='mc')add('img',scene).src='landscape.svg'
      else if(typeof gameArt==='function'&&/^[a-z0-9]{1,8}$/.test(id))scene.innerHTML=gameArt(id)||gameArt('custom')
      shortcut(desk,'status','Server status','▥')
    }
    shortcut(desk,'draft','Draft','✎')
    if(!prefix){
      shortcut(desk,'summary','Server summary','◫')
      shortcut(desk,'library','Profiles','▤')
      shortcut(desk,'operations','Operations','▷')
    }
    shortcut(desk,'performance','Performance','▥')
    if(ownerDevice){
      const tools=prefix?[['profile','Profile Editor','✎'],['players','Players','♟'],['chat','Chat','✉'],
        ['commands','Server Commands','⌘'],['tools','Game Tools','⚙']]:
        [['schedules','Schedules','◷'],['discord','Discord','◉'],['agents','AI Agents','✦']]
      if(!prefix)tools.push(['embeds','Send embed','✉'],['replies','Manage replies','↩'],['providers','Providers','⚙'])
      for(const [id,label,mark] of tools)if(granted(prefix,id==='tools'?'verify':id))shortcut(desk,id,label,mark)
      const game=cards.get(prefix)?.server.gameId
      if(isOwner&&prefix)shortcut(desk,'launcher','Launcher','▷')
      if(isOwner&&['mc','hy','pz','spt'].includes(game))shortcut(desk,'mods','Mods','◩')
      if(!granted(prefix,'commands'))return desk
      if(['mc','hy','pz'].includes(game))shortcut(desk,'items','Item Spawner','◈')
      if(game==='pz'){
        shortcut(desk,'vehicles','Vehicle Spawner','⛟')
        shortcut(desk,'modded','Modded Spawner','◇')
      }
    }
    return desk
  }
  function syncDesktop(logs,showLogs){
    let changed=!desks.size
    const home=desks.get('')||newDesk('')
    for(const [key,desk] of desks){
      if(key&&!cards.has(key)){
        for(const win of desk.apps.values())win.dispose?.()
        desk.icon.remove()
        desk.nav?.remove()
        desk.remove()
        desks.delete(key)
        changed=true
      }
    }
    for(const [key,{server}] of cards){
      const desk=desks.get(key)||newDesk(key)
      if(server.configRevision&&typeof window.mountLanConfig==='function'){
        if(!desk.configIcon){desk.configIcon=shortcut(desk,'config','Config Editor','⚙');changed=true}
      }else if(desk.configIcon){
        desk.apps.get('config')?.dispose?.()
        desk.apps.get('config')?.remove()
        desk.apps.delete('config')
        desk.configIcon.remove()
        desk.configIcon=null
        changed=true
      }
      if(!desk.icon){
        changed=true
        desk.icon=shortcut(home,'server',server.name,'▣',key)
        if(typeof gameBadge==='function')desk.icon.querySelector('span').innerHTML=gameBadge(server.gameId)||gameBadge('custom')
      }
      text(desk.icon.querySelector('small'),server.name)
      desk.icon.setAttribute('aria-label',[server.name,server.status].filter(Boolean).join(' · '))
      if(!desk.nav){
        desk.nav=add('button',el('workspaceBar'))
        desk.nav.onclick=()=>navigate(key)
      }
      text(desk.nav,server.prefix)
      desk.nav.classList.toggle('running',!!server.online)
      desk.nav.setAttribute('aria-label',desk.icon.getAttribute('aria-label'))
      desk.icon.classList.toggle('online',!!server.online)
    }
    const grouped=new Map()
    for(const line of logs){
      if(!grouped.has(line.source))grouped.set(line.source,[])
      grouped.get(line.source).push(line)
    }
    for(const [key,desk] of desks){
      if(showLogs&&(!key||cards.get(key).server.canLogs!==false)){
        if(!desk.logIcon){desk.logIcon=shortcut(desk,'logs','Live logs','≡');changed=true}
        desk.events=key?grouped.get(key)||[]:logs
        desk.apps.get('logs')?.refreshLogs?.()
      }else if(desk.logIcon){
        desk.logIcon.remove()
        desk.logIcon=null
        desk.events=[]
        desk.apps.get('logs')?.remove()
        desk.apps.delete('logs')
        changed=true
      }
    }
    if(changed||!desks.has(current))navigate(desks.has(current)?current:'',overview)
    else if(current&&!overview)text(el('workspaceName'),cards.get(current).server.name)
  }
  const logLines=logs=>logs.slice(-150).map(l=>[l.time,l.level,l.source,l.text].filter(Boolean).join('  ')).join('\n')||'No recent server activity.'
  el('openEcc').onclick=()=>{choosing=false;showPage()}
  el('chooseWorkspace').onclick=()=>{choosing=true;showPage()}
  el('accountSettings').onclick=()=>el('personal').click()
  for(const button of document.querySelectorAll('#workspaceBar [data-view]')){
    button.onclick=()=>{
      const desk=desks.get('')
      const app=button.dataset.view
      const host=desk.apps.get('performance')
      if(app!=='performance'&&host?.restore)host.hidden=true
      navigate('',false,true)
      openApp(desk,app,button.textContent,desk.querySelector('[data-app="'+app+'"]'))
      window.eccNavigation?.select(button,desk.apps.get(app)?.querySelector('.windowBody'))
    }
  }
  el('overview').onclick=()=>navigate(current,!overview)
  el('home').onclick=()=>{
    const board=desks.get('')?.apps.get('performance')
    if(board?.restore)board.hidden=true
    const library=desks.get('')?.apps.get('library')
    if(library)library.hidden=true
    navigate('')
  }
  el('disconnect').onclick=()=>send('logout')
  el('fullscreen').hidden=!document.fullscreenEnabled
  el('fullscreen').onclick=async()=>{
    try{
      if(document.fullscreenElement)await document.exitFullscreen()
      else await document.documentElement.requestFullscreen()
    }catch{note('Fullscreen unavailable in this browser.',true)}
  }
  document.addEventListener('fullscreenchange',()=>text(el('fullscreen'),document.fullscreenElement?'Exit fullscreen':'Fullscreen'))
  function create(){
    const c={row:document.createElement('article')}
    const identity=add('div',c.row)
    c.name=add('h3',identity)
    c.game=add('small',identity)
    c.status=add('div',c.row)
    for(const label of ['Players','CPU','RAM','Uptime']){
      const cell=add('div',c.row)
      add('small',cell,label)
      c[label]=add('span',cell)
    }
    const group=add('div',c.row)
    group.className='actions'
    for(const a of actions){
      const btn=c[a]=add('button',group,title(a))
      btn.className=a
      btn.onclick=()=>ask(c.server,a)
    }
    el('servers').append(c.row)
    return c
  }
  function paint({username,role,workspaceDevice=null,servers,metrics,operations,logs=[],ecc=true,canManage=false,showLogs=true,avatar,theme,compact}){
    if(!username||!role)throw Error()
    if(account&&(account!==username||ownerDevice!==workspaceDevice))clearView()
    isOwner=role==='Owner'&&!!workspaceDevice
    ownerDevice=workspaceDevice
    for(const button of document.querySelectorAll('[data-owner-view]'))button.hidden=!isOwner
    account=username
    const integrations=el('integrations')
    integrations.hidden=role!=='Owner'||!metrics
    text(integrations,integrations.hidden?'':'Bot '+(metrics.bot||'—')+' · AI '+(metrics.localAi==='hermes'?'Hermes':metrics.localAi==='local'?'local':'—'))
    el('exitReview').hidden=role!=='Owner'
    appearance({avatar,theme,compact})
    el('personal').hidden=false
    el('manage').hidden=!canManage
    if(!canManage&&!el('administration').hidden)closePanel()
    el('noAccess').hidden=ecc
    el('logs').hidden=!showLogs
    if(!Array.isArray(servers)||!Array.isArray(logs))throw Error()
    for(const id of ['cpu','ram','gpu']){
      el(id).parentElement.hidden=!metrics
      text(el(id),number(metrics?.[id],'%'))
    }
    text(el('running'),servers.filter(s=>s.online).length+' / '+servers.length)
    el('empty').hidden=!!servers.length
    const remaining=new Set(cards.keys())
    for(const s of servers){
      const c=cards.get(s.prefix)||create()
      remaining.delete(s.prefix)
      cards.set(s.prefix,c)
      c.server=s
      for(const a of actions)c[a].hidden=s.canControl!==true||(s.allowed&&!s.allowed.includes(a))
      text(c.name,s.name)
      text(c.game,[s.game,s.prefix].filter(Boolean).join(' · '))
      text(c.status,s.status||'Unknown')
      c.status.classList.toggle('online',!!s.online)
      text(c.Players,number(s.players)+' / '+number(s.capacity))
      text(c.CPU,number(s.cpu,'%'));text(c.RAM,number(s.ram,' GiB'))
      text(c.Uptime,s.uptime||'—')
    }
    for(const id of remaining){cards.get(id).row.remove();cards.delete(id)}
    if(remaining.size)note('')
    if(pending){
      const s=cards.get(pending.prefix)?.server
      if(!s||s.canControl!==true||s.revision!==pending.revision||s.online!==pending.online||s.players!==pending.players||!s['can'+title(pending.action)]){
        dismiss()
        note('Server details changed. Review the current status before confirming again.',true)
      }
    }
    updateSources(servers,logs)
    el('login').hidden=true
    if(ecc){sampleViews(metrics,servers,operations);syncDesktop(logs,showLogs)}
    else resetDesktop()
    showPage()
    el('leave').hidden=false
    el('secret').value=el('username').value=''
    text(el('last'),'Updated '+new Date().toLocaleTimeString())
    text(el('link'),username+' · '+role)
    el('link').classList.add('live')
    text(el('warning'),'')
    goodUntil=Date.now()+8000
    clearTimeout(expire)
    expire=setTimeout(()=>{suspend();send()},8000)
  }
  function suspend(){
    clearTimeout(expire)
    goodUntil=0
    dismiss()
    closePanel()
    el('dashboard').hidden=el('chooser').hidden=el('personal').hidden=el('manage').hidden=true
    syncBoard()
    el('link').classList.remove('live')
    text(el('link'),'Reconnecting…')
    controls()
  }
  async function send(op='status',payload={}){
    if(location.protocol!=='https:'){disconnect('Use the HTTPS address shown by ECC.');return}
    const action=op==='action'||op==='exit-review',logout=op==='logout'
    if(logout||(action&&busy==='status')){generation++;request?.abort();busy='';clearTimeout(refresh)}
    if(busy||(action&&(!account||document.hidden)))return
    const id=generation,start=performance.now()
    const controller=request=new AbortController()
    const timeout=setTimeout(()=>controller.abort(),action?30000:8000)
    busy=op;clearTimeout(refresh)
    let poll=false
    if(logout){
      clearView()
      el('login').hidden=true
      el('leave').disabled=true
      text(el('link'),'Signing out…')
    }else if(action){
      controls()
      note(op==='exit-review'?'Requesting local review…':'Requesting '+payload.action+' for '+payload.prefix+'…')
    }
    trace('DEBUG','Sending '+op+' request.')
    try{
      const response=await fetch('/api/'+op,{method:'POST',mode:'same-origin',credentials:'same-origin',cache:'no-store',redirect:'error',
        signal:controller.signal,headers:{'Content-Type':'application/json'},body:JSON.stringify(payload)})
      if(id!==generation)return
      if(logout){
        if(response.status!==204&&response.status!==401)throw Error()
        tabs?.postMessage('logout');disconnect();el('username').focus();return
      }
      if(response.status===401||response.status===403){
        trace('CONTEXT','Sign-in required.')
        disconnect(op==='login'?'Sign-in failed. Check your username and password.':
          account||action||response.status===403?'Access ended. Sign in again or contact your ECC administrator.':'')
        return
      }
      if(op==='status'&&account&&(response.status===429||response.status>=500))throw Error()
      if(response.status===429){disconnect('Too many requests. Wait a moment before signing in again.',true);return}
      const data=await response.json()
      if(id!==generation)return
      if(!response.ok||data.ok!==true){
        trace('ERROR','ECC declined the '+op+' request.')
        if(!action){disconnect('Request declined. Check LAN access with your ECC administrator.',true);return}
        note(data.error||'Request declined by ECC.',true)
      }else if(action){
        note(data.message||'Request accepted. Checking server status…')
      }else if(op==='login')tabs?.postMessage('login')
      else if(!document.hidden)paint(data)
      poll=true
    }catch{
      if(id!==generation)return
      trace('ERROR','The '+op+' request could not be verified.')
      if(logout){disconnect('Sign-out unconfirmed. Retry before leaving this device.',true);return}
      if(action){note('Outcome unknown. Check server activity before retrying.',true);poll=true}
      else if(op==='status'&&account){suspend();poll=true}
      else disconnect('No response. Check the address, certificate and LAN access in ECC.',true)
    }finally{
      clearTimeout(timeout)
      if(logout)el('leave').disabled=false
      if(id===generation){
        busy=''
        if(action)goodUntil=0
        controls()
        if(poll&&!document.hidden)refresh=setTimeout(()=>send(),op==='status'&&account?
          (boardActive?Math.max(100,500-(performance.now()-start)):3000):0)
      }
      if(op!=='status'||performance.now()-start>500)trace('PERF',op+' round trip',start)
    }
  }
  el('login').onsubmit=e=>{
    e.preventDefault()
    if(busy)return
    const username=el('username').value.trim(),password=el('secret').value,remember=el('remember').checked
    if(!username||!password){text(el('failure'),'Enter your username and password.');return}
    el('secret').value=''
    el('remember').checked=false
    el('login').hidden=el('leave').hidden=true
    el('connect').disabled=true
    text(el('failure'),'')
    text(el('link'),'Signing in…')
    send('login',{username,password,remember,device:navigator.platform||'Web browser'})
  }
  el('leave').onclick=()=>send('logout')
  el('exitReview').onclick=()=>el('exitDialog').showModal()
  el('exitCancel').onclick=()=>el('exitDialog').close()
  el('exitRequest').onclick=()=>{
    el('exitDialog').close()
    if(account&&Date.now()<goodUntil)send('exit-review',{confirm:'review'})
  }
  el('cancel').onclick=()=>modal.close()
  modal.onclose=()=>{if(!modal.open)dismiss()}
  el('apply').onclick=()=>{
    if(!pending||!allowed(pending,pending.action))return
    const {action,prefix,revision}=pending
    pending=null;modal.close()
    send('action',{action,prefix,revision})
  }
  el('follow').onclick=e=>{
    const on=e.currentTarget.getAttribute('aria-pressed')!=='true'
    e.currentTarget.setAttribute('aria-pressed',String(on))
    if(on)feed.scrollTop=feed.scrollHeight
  }
  el('foldLogs').onclick=e=>{
    feed.hidden=!feed.hidden
    renderFeed()
    e.currentTarget.setAttribute('aria-expanded',String(!feed.hidden))
    text(e.currentTarget,feed.hidden?'Expand':'Collapse')
    if(!feed.hidden&&el('follow').getAttribute('aria-pressed')==='true')feed.scrollTop=feed.scrollHeight
  }
  if(matchMedia('(max-height: 480px)').matches)el('foldLogs').click()
  document.addEventListener('visibilitychange',()=>{
    if(busy==='logout'||(!el('login').hidden&&busy!=='login'))return
    if(document.hidden){
      if(busy==='status'){generation++;request.abort();busy=''}
      clearTimeout(refresh);clearTimeout(expire)
      closePanel();dismiss();goodUntil=0
      el('dashboard').hidden=el('chooser').hidden=true
      syncBoard()
    }else send()
  })
  window.addEventListener('pagehide',()=>disconnect())
  window.addEventListener('pageshow',e=>{if(e.persisted){el('login').hidden=true;send()}})
  window.mountLanConfig=(body,row)=>{
    body.classList.add('workspaceTool')
    const controller=new AbortController()
    const key={prefix:row.prefix,profileRevision:row.configRevision}
    const files=add('select',body),reload=add('button',body,'Reload')
    files.setAttribute('aria-label','Server config file')
    const message=add('p',body),bar=add('div',body,'','configBar'),fields=add('div',body,'','configFields')
    message.setAttribute('role','status')
    let pending=false,revision
    async function call(op,extra={}){
      const res=await fetch('/api/config',{method:'POST',mode:'same-origin',redirect:'error',cache:'no-store',
        signal:controller.signal,headers:{'Content-Type':'application/json'},
        body:JSON.stringify({...key,op,fileId:files.value,...extra})})
      if(!res.ok)throw Error()
      return res.json()
    }
    async function run(op,fn){
      if(pending)return
      const start=performance.now()
      pending=reload.disabled=files.disabled=fields.inert=bar.inert=true
      text(message,'Working…')
      trace('DEBUG','Config '+op)
      try{
        await fn()
        trace('CONTEXT','Config '+op+' completed.')
      }catch{
        if(!controller.signal.aborted){
          text(message,'Could not confirm this operation. Check the file on the host and reload before retrying.')
          trace('ERROR','Config '+op+' unconfirmed.')
        }
      }finally{
        pending=reload.disabled=files.disabled=fields.inert=bar.inert=false
        trace('PERF','Config '+op,start)
      }
    }
    async function load(){
      bar.replaceChildren()
      fields.replaceChildren()
      if(!files.value){text(message,'No configuration files available.');return}
      const doc=await call('read')
      revision=doc.revision
      text(message,doc.fields.length?'Only approved gameplay settings appear here. Reload discards local edits.':'No browser-editable settings in this file. Use the host for advanced fields.')
      if(!doc.fields.length)return
      const filter=add('input',bar),toggleView=add('button',bar,'Edit as text')
      const apply=add('button',fields,'Save changes'),source=add('textarea',fields)
      source.setAttribute('aria-label','Editable settings, one key=value per line')
      source.spellcheck=false
      source.hidden=true
      filter.placeholder='Filter settings'
      filter.setAttribute('aria-label','Filter settings')
      const controls=[]
      for(const field of doc.fields){
        const group=add('div',fields),label=add('label',group,field.key)
        const toggle=/^(true|false)$/i.test(field.value)
        const input=add(toggle?'select':'input',label)
        if(toggle)input.append(new Option('True','true'),new Option('False','false'))
        else if(/^[\d.]+$/.test(field.value)){input.type='number';input.min='0';input.step='any'}
        input.required=true
        input.value=toggle?field.value.toLowerCase():field.value
        controls.push({group,input,field,original:input.value})
      }
      filter.oninput=()=>{
        for(const c of controls)c.group.hidden=!source.hidden||!c.field.key.toLowerCase().includes(filter.value.trim().toLowerCase())
      }
      function readText(){
        const lines=source.value.trimEnd().split(/\r?\n/)
        const values=lines.map(line=>line.slice(line.indexOf('=')+1).trim())
        if(lines.length!==controls.length||controls.some(({field,input},i)=>
          !lines[i].startsWith(field.key+'=')||!values[i]||
          (input.tagName==='SELECT'&&!/^(true|false)$/.test(values[i]))||
          (input.type==='number'&&!/^\d+(\.\d+)?$/.test(values[i])))){
          text(message,'Keep each setting in its original order and edit only the value after =.')
          return false
        }
        controls.forEach(({input},i)=>{input.value=values[i]})
        return true
      }
      toggleView.onclick=()=>{
        if(source.hidden)source.value=controls.map(({field,input})=>field.key+'='+input.value).join('\n')
        else if(!readText())return
        source.hidden=!source.hidden
        text(toggleView,source.hidden?'Edit as text':'Show controls')
        filter.hidden=!source.hidden
        filter.oninput()
      }
      apply.onclick=()=>{
        if(!source.hidden&&!readText())return
        const edited=controls.filter(c=>c.input.value!==c.original)
        if(!edited.length)return text(message,'No settings changed.')
        if(edited.length>100||edited.some(c=>!c.input.checkValidity()))return text(message,'Check the values and edit up to 100 settings at once.')
        const changes=edited.map(({field,input})=>({id:field.id,value:input.value}))
        run('save',async()=>{
          const result=await call('save',{changes,revision})
          revision=result.revision
          for(const c of edited)c.original=c.input.value
          text(message,(edited.length===1?edited[0].field.key:edited.length+' settings')+' saved. Some changes require a server restart.')
        })
      }
    }
    files.onchange=()=>run('read',load)
    reload.onclick=()=>run('list',async()=>{
      const previous=files.value
      const data=await call('list')
      files.replaceChildren(...data.files.map(f=>new Option(f.name,f.fileId,false,f.fileId===previous)))
      await load()
    })
    reload.click()
    return ()=>controller.abort()
  }
  // Measure paint opportunities independently of status polling. No per-frame I/O.
  const inputDelays=[]
  if(globalThis.PerformanceObserver?.supportedEntryTypes?.includes('event')){
    const observer=new PerformanceObserver(list=>{
      if(!account||document.hidden||el('dashboard').hidden)return
      for(const event of list.getEntries()){
        if(event.interactionId&&Number.isFinite(event.duration))inputDelays.push(Math.round(event.duration))
      }
      if(inputDelays.length>128)inputDelays.splice(0,inputDelays.length-128)
    })
    observer.observe({type:'event',durationThreshold:16})
  }
  let sampling
  function sample(){
    if(document.hidden||!account||el('dashboard').hidden||sampling===generation)return
    const epoch=generation
    sampling=epoch
    let first,last,frames=0,slow=0,missed=0,peak=0
    function frame(t){
      if(epoch!==generation||document.hidden||el('dashboard').hidden){
        if(sampling===epoch)sampling=undefined
        return
      }
      first??=t
      if(last!==undefined){
        frames++
        const delay=t-last
        if(delay>20)slow++
        if(delay>16.67)missed++
        peak=Math.max(peak,delay)
      }
      last=t
      const elapsed=Math.round(t-first)
      if(elapsed<5000){requestAnimationFrame(frame);return}
      sampling=undefined
      const delays=inputDelays.splice(0).sort((a,b)=>a-b)
      const inputCount=delays.length,inputP95=delays[Math.ceil(inputCount*.95)-1]||0
      if(elapsed>=120000)return
      const counts=Array.from(events)
      events.fill(0)
      fetch('/api/timing',{method:'POST',mode:'same-origin',redirect:'error',
        headers:{'Content-Type':'application/json'},body:JSON.stringify({frames,slow,elapsed,inputCount,inputP95,missed,peak:Math.round(peak*10)/10,counts})})
        .then(response=>{if(!response.ok)throw Error()})
        .catch(()=>{
          if(epoch!==generation||!account)return
          counts.forEach((n,i)=>events[i]=Math.min(65535,n+events[i]))
          trace('ERROR','Browser timing delivery interrupted. Counts will be included in the next sample.')
        })
    }
    requestAnimationFrame(frame)
  }
  // Keep host samples in this session only. Server history comes from the
  // current authorized snapshot so a permission change also removes its data.
  let viewServers=[], operationRows,hostAvailable=false,boardActive=false,lastSample=0,clockOffset
  // The global Performance window is the only owner of the shared host canvas.
  // Continue collecting on other pages, but never schedule a paint there.
  function syncBoard(){
    const board=el('fleetPerformance')
    const active=!!board&&hostAvailable&&!document.hidden&&!board.closest('.appWindow[hidden],.desk[hidden],#desktop[hidden],#dashboard[hidden]')&&
      !board.parentElement.querySelector('.viewRows:not([hidden])')
    const nav=document.querySelector('#workspaceBar [data-view="performance"]')
    if(nav&&nav.getAttribute('aria-pressed')!==String(active))nav.setAttribute('aria-pressed',String(active))
    const library=desks.get('')?.apps.get('library')
    const showingLibrary=!!library&&!library.hidden&&!current&&!overview
    const libraryNav=document.querySelector('#workspaceBar [data-view="library"]')
    if(libraryNav&&libraryNav.getAttribute('aria-pressed')!==String(showingLibrary))libraryNav.setAttribute('aria-pressed',String(showingLibrary))
    if(!overview&&!current&&account){
      const home=!active&&!showingLibrary
      if(el('home').getAttribute('aria-pressed')!==String(home))el('home').setAttribute('aria-pressed',String(home))
      text(el('workspaceName'),showingLibrary?'Profiles':active?'Performance':'Dashboard')
    }
    if(boardActive===active)return
    boardActive=active
    el('metrics').hidden=active
    if(active){
      board.hidden=false
      window.eccPerformance.mount(board)
      if(!busy&&account){clearTimeout(refresh);refresh=setTimeout(()=>send(),0)}
    }else{
      window.eccPerformance.leave()
      if(board)board.hidden=true
    }
  }
  function clearBoard(){
    hostAvailable=false
    syncBoard()
    window.eccPerformance?.resetBrowser()
    lastSample=0
    clockOffset=undefined
  }
  function collectHost(metrics){
    if(!metrics){if(hostAvailable)clearBoard();return}
    hostAvailable=true
    // Capture clock skew once, never turn network jitter into sample spacing.
    const samples=metrics.samples||[]
    if(!samples.length||!Number.isFinite(metrics.sampledAt))return
    const skew=Date.now()-metrics.sampledAt
    if(clockOffset==null||Math.abs(skew-clockOffset)>6000){
      if(clockOffset!=null){
        clearBoard()
        hostAvailable=true
        trace('CONTEXT','Clock changed. Started a fresh host chart history.')
      }
      clockOffset=skew
    }
    for(const point of samples){
      if(point.time<=lastSample||!Number.isFinite(point.time))continue
      lastSample=point.time
      window.eccPerformance.sample({...point,time:point.time+clockOffset,servers:[]})
    }
  }
  function resetViews(){
    clearBoard()
    viewServers=[]
    operationRows=null
  }
  function sampleViews(metrics,servers,operations){
    viewServers=servers
    operationRows=operations
    collectHost(metrics)
    for(const desk of desks.values()){
      for(const win of desk.apps.values()){
        // Hidden trends get the newest rows on restore in openApp/navigate.
        if((win.dataset.app==='performance'||win.dataset.app==='library')&&(desk.hidden||win.hidden||overview||document.hidden))continue
        win.refreshView?.()
      }
    }
  }
  function trend(parent,label,unit){
    const panel=el('trendTemplate').content.firstElementChild.cloneNode(true)
    parent.append(panel)
    text(panel.querySelector('strong'),label)
    const value=panel.querySelector('b'), info=panel.querySelector('small'), line=panel.querySelector('path')
    return (rows,index,now)=>{
      const points=rows.filter(r=>Number.isFinite(r[index]))
      text(value,number(now,unit))
      const peak=Math.max(0,...points.map(r=>r[index]))
      const scale=unit==='%'?Math.max(100,peak):Math.max(.01,peak)
      const start=rows[0]?.[0],span=rows.at(-1)?.[0]-start
      let path='',continuous=false
      for(const row of rows){
        if(!Number.isFinite(row[index])){continuous=false;continue}
        const x=span>0?300*(1-window.eccGraphs.ageFraction(rows.at(-1)[0]-row[0],span,span)):300
        const y=78-76*row[index]/scale
        path+=(continuous?'L':'M')+x.toFixed(1)+' '+y.toFixed(1)+'h0.1'
        continuous=true
      }
      if(line.getAttribute('d')!==path)line.setAttribute('d',path)
      text(info,points.length?'Peak '+number(peak,unit)+' · '+points.length+' readings · '+Math.round(span/1000)+'s':'No readings available')
    }
  }
  function mountView(win,body,app,prefix){
    const heading=add('div',body,'','viewHeading')
    const content=add('div',body,'','viewRows')
    const empty=add('p',body)
    if(app==='performance'){
      const select=add('select',heading)
      select.setAttribute('aria-label','Performance source')
      select.hidden=!!prefix
      const title=add('strong',heading)
      if(!prefix){
        const board=add('section',body)
        board.id='fleetPerformance'
        board.dataset.hostOnly='true'
        board.hidden=true
        body.classList.add('browserPerformance')
        win.dispose=()=>{board.hidden=true;window.eccPerformance.leave()}
      }
      content.classList.add('trendGrid')
      let source,charts,options
      const draw=()=>{
        const key=prefix||select.value
        const server=viewServers.find(s=>s.prefix===key)
        content.hidden=!server
        if(!prefix)syncBoard()
        text(title,server?.name||'')
        if(!server)return
        const rows=(server.history||[]).slice(-60)
        if(source!==key){
          source=key
          content.replaceChildren()
          charts=[trend(content,'CPU','%'),trend(content,'RAM',' GiB')]
        }
        const values=[server.cpu,server.ram]
        charts.forEach((chart,i)=>chart(rows,i+1,values?.[i]))
      }
      select.onchange=draw
      win.refreshView=()=>{
        const choices=viewServers.map(s=>[s.prefix,s.name])
        if(hostAvailable)choices.unshift(['','Host PC'])
        const signature=JSON.stringify(choices)
        if(options!==signature){
          const previous=select.value
          select.replaceChildren(...choices.map(([key,label])=>new Option(label,key)))
          if(choices.some(([key])=>key===previous))select.value=previous
          options=signature
        }
        if(prefix?!viewServers.some(s=>s.prefix===prefix):!choices.length){
          content.hidden=true;content.replaceChildren();source=undefined;text(title,'No performance data available');return
        }
        if(!win.hidden&&!win.parentElement.hidden)draw()
      }
    }else if(app==='operations'){
      let signature
      win.refreshView=()=>{
        const rows=(operationRows||[]).filter(r=>viewServers.some(s=>s.prefix===r.prefix))
        const next=JSON.stringify(rows)
        if(next!==signature){
          content.replaceChildren()
          for(const r of rows){
            const row=add('div',content,'','viewEntry')
            add('strong',row,r.prefix+' · '+r.action)
            add('span',row,r.state)
            add('small',row,r.next>0?new Date(r.next).toLocaleString():'—')
          }
          signature=next
        }
        text(heading,'Operations · '+rows.length)
        text(empty,!operationRows?'Operations unavailable':rows.length?'':'No operations to show.')
      }
    }else{
      const library=app==='library'
      const filter=add('input',heading)
      filter.type='search'
      filter.placeholder='Find name, game or prefix'
      filter.setAttribute('aria-label','Filter profiles')
      let state,order,sorted=''
      if(library){
        const select=(label,options)=>{
          const field=add('select',heading)
          field.setAttribute('aria-label',label)
          for(const [value,name] of Object.entries(options))add('option',field,name).value=value
          field.onchange=()=>win.refreshView()
          return field
        }
        state=select('Filter by status',{all:'All profiles',online:'Online',offline:'Offline'})
        order=select('Sort profiles',{default:'Library order',name:'Profile A–Z',game:'Game A–Z',prefix:'ID A–Z'})
      }
      const total=add('strong',heading)
      const items=new Map()
      content.classList.toggle('profileGrid',library)
      win.refreshView=()=>{
        const query=filter.value.trim().toLowerCase()
        let count=0,online=0,players=0,known=0
        const remaining=new Set(items.keys())
        for(const s of viewServers){
          remaining.delete(s.prefix)
          let item=items.get(s.prefix)
          if(!item){
            const row=add('button',content,'','viewEntry')
            row.onclick=()=>{if(cards.has(s.prefix))navigate(s.prefix)}
            item={row,name:add('strong',row),state:add('span',row),game:add('small',row),stats:add('small',row)}
            items.set(s.prefix,item)
          }
          item.row.hidden=![s.name,s.game,s.prefix].join(' ').toLowerCase().includes(query)||
            !!(library&&state.value!=='all'&&(state.value==='online'?!s.online:s.online||s.status!=='Offline'))
          text(item.name,s.name)
          text(item.game,[s.prefix,s.game].filter(Boolean).join(' · '))
          text(item.state,s.status||'Unknown')
          item.state.classList.toggle('online',!!s.online)
          text(item.stats,library?'Uptime '+(s.uptime||'—'):number(s.players)+' / '+number(s.capacity)+' players · CPU '+number(s.cpu,'%')+' · RAM '+number(s.ram,' GiB'))
          if(!item.row.hidden){
            count++
            if(s.online)online++
            if(Number.isFinite(s.players)){players+=s.players;known++}
          }
        }
        for(const key of remaining){items.get(key).row.remove();items.delete(key)}
        if(library){
          const key=order.value
          const signature=JSON.stringify([key,...viewServers.map(s=>[s.prefix,s[key]])])
          if(signature!==sorted){
            sorted=signature
            const list=key==='default'?viewServers:[...viewServers].sort((a,b)=>String(a[key]||'').localeCompare(String(b[key]||''),undefined,{numeric:true}))
            let next=content.firstElementChild
            for(const s of list){
              const row=items.get(s.prefix).row
              if(row!==next)content.insertBefore(row,next)
              next=row.nextElementSibling
            }
          }
        }
        text(total,online+' / '+count+' online · '+(known?players:'—')+' players'+(known&&known<count?' (partial)':''))
        text(empty,count?'':query||viewServers.length?'No matching profiles.':'No profiles available.')
      }
      filter.oninput=win.refreshView
    }
    win.refreshView()
  }

  setInterval(sample,30000)
  send()
})()
