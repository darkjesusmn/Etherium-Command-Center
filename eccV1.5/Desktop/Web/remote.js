'use strict'
;globalThis.eccScriptTrace?.('start','remote.js')
;(()=>{
  // The authenticated desktop loads this file as lan-session.js before diagnostics.
  const boot=performance.now()
  const desktopSession=location.pathname==='/desktop'
  if(desktopSession)window.eccSessionStartup={boot}
  const channel=typeof BroadcastChannel==='function'?new BroadcastChannel('ecc-session'):null
  const back=()=>{document.documentElement.hidden=true;location.replace('/ecc')}
  async function post(op,payload={},timeout=9000,review){
    const response=await fetch('/api/'+op,{method:'POST',mode:'same-origin',credentials:'same-origin',cache:'no-store',
      redirect:'error',signal:AbortSignal.timeout(timeout),headers:{'Content-Type':'application/json'},body:JSON.stringify(payload)})
    if(review&&op==='host'&&payload.op==='InstallUpdate'){
      const id=Number(response.headers?.get('X-ECC-Journal-Request'))
      if(Number.isInteger(id)&&id>0&&id<=2147483647)review.id=id
    }
    if(response.status===204)return {}
    if(op==='status'&&response.status===503&&response.headers?.get('X-ECC-Restart')==='update')
      throw Object.assign(Error('ECC is restarting for an update.'),{updateRestart:true})
    if(response.status===401||response.status===403){
      if(window.eccLan)disconnect()
      throw Error('Sign in to continue.')
    }
    if(!response.ok)throw Error('ECC declined this request. Check access and retry.')
    const data=await response.json()
    if(!data.ok)throw Error(data.error||'Request declined.')
    return data
  }
  if(!desktopSession){
    const id=name=>document.getElementById(name)
    const login=id('login'),connect=id('connect'),failure=id('failure')
    id('link').textContent='Checking session…'
    id('host').textContent=location.host
    const enter=()=>location.replace('/desktop')
    id('openEcc').onclick=enter
    let sequence=0
    async function check(payload){
      const start=performance.now(),request='remote.js #'+(++sequence)+' '+(payload?'sign in':'session check')
      const report=(level,detail)=>console.debug('[ECC]',level,request,detail,Math.round(performance.now()-start))
      report('DEBUG','Checking access. Attempt 1.')
      connect.disabled=true;failure.textContent=''
      try{
        if(payload){await post('login',payload);channel?.postMessage('login')}
        const data=await post('status')
        if(!data.ecc&&data.ecc!==undefined){id('link').textContent='Access denied';id('noAccess').hidden=false;login.hidden=false;report('CONTEXT','Access refused. Sign-in remains available.');return}
        report('CONTEXT','Session confirmed. Opening the authorized view.')
        if(location.pathname==='/'){id('link').textContent='Signed in';login.hidden=true;id('chooser').hidden=false}
        else enter()
      }catch(e){
        report('CONTEXT','Session unconfirmed. The sign-in form remains available.')
        if(payload)report('ERROR','Sign-in failed. Check credentials and connection, then select Sign in and verify access.')
        login.hidden=false
        id('link').textContent='Sign in'
        failure.textContent=payload?'Could not sign in. Check your credentials and connection.':''
      }finally{connect.disabled=false;report('PERF','Session check elapsed ms')}
    }
    login.onsubmit=e=>{
      e.preventDefault()
      const username=id('username').value.trim(),password=id('secret').value,remember=id('remember').checked
      id('secret').value='';id('remember').checked=false
      if(username&&password&&!connect.disabled)check({username,password,remember,device:navigator.platform||'Web browser'})
    }
    check()
    return
  }
  window.eccProfileStore=true
  let resolveReady
  const lan=window.eccLan={ready:new Promise(resolve=>resolveReady=resolve)}
  const template=document.getElementById('lanControls').content
  const controls=new Map([...template.querySelectorAll('[id]')].map(node=>[node.id,node]))
  const el=id=>controls.get(id)
  const cards=new Map(),activeTasks=new Set()
  let generation=0,goodUntil=0,account='',ownerDevice=null,isOwner=false,refresh,flight,expired=false
  const granted=(prefix,tool)=>isOwner||cards.get(prefix)?.server.tools?.includes(tool)
  const notice=document.createElement('output')
  notice.className='lanNotice';notice.hidden=true;notice.role='status'
  document.body.append(notice)
  let hideNotice
  function note(message,error=false){
    notice.hidden=false;notice.textContent=message;notice.classList.toggle('error',error)
    clearTimeout(hideNotice);hideNotice=setTimeout(()=>notice.hidden=true,6000)
  }
  const admin=document.createElement('dialog')
  admin.append(el('administration'))
  for(const node of [admin,el('personalDialog'),el('toolReview'),el('exitDialog')]){
    node.classList.add('lanDialog')
    document.body.append(node)
  }
  admin.oncancel=()=>closePanel()
  function showPage(){if(el('administration').hidden)admin.close();else if(!admin.open)admin.showModal()}
  function disconnect(reload=false){
    expired=true
    lan.ending=true
    generation++
    goodUntil=0
    clearTimeout(refresh)
    for(const task of activeTasks)task.abort()
    personalRequest?.abort()
    document.documentElement.hidden=true
    if(reload===true)location.reload()
    else back()
  }
  if(channel)channel.onmessage=disconnect
  const title=a=>a[0].toUpperCase()+a.slice(1)

  const text=(node,value)=>{if(node.textContent!==value)node.textContent=value}
  // Fixed-size aggregates travel on the authenticated timing request. Keep
  // free text, tool arguments and exceptions entirely out of the payload.
  const events=new Uint16Array(12)
  // Deferred scripts can fail before account hydration. Keep only bounded
  // package codes on this page and deliver via the authenticated sample.
  // Append only. LanConsole maps these indexes independently. The status
  // response negotiates support and binds reports to the signed-in session.
  const reportActions='unknown startup click change submit start stop restart startAll stopAll addProfile serverAuth openJournal copy clear collapse send updateBadge confirm connect openEcc save cancel apply refresh'.split(' ')
  const reportReasons='unknown resource load initialize execute reject TypeError ReferenceError SyntaxError RangeError Error deliveryUnknown refreshFailed'.split(' ')
  const failures=new Map()
  let timingSession
  function queueFailure(entry){
    if(expired||failures.size>=4)return false
    failures.set(entry.join('-'),entry)
    return true
  }
  lan.interfaceFailure=(code,operation,reason,request=0)=>{
    if(!Number.isInteger(code)||code<0||code>=500||!Number.isInteger(request)||request<0||request>2147483647)return false
    return queueFailure([code,Math.max(0,reportActions.indexOf(operation)),Math.max(0,reportReasons.indexOf(reason)),request])
  }
  const levels=['DEBUG','CONTEXT','ERROR','PERF']
  window.eccDiagnostic=lan.diagnostic=(level,area,message,ms,requestId)=>{
    const index=levels.indexOf(level)
    if(account&&index>=0){
      const slot=(area==='Performance'?0:area==='Navigation'?4:8)+index
      if(events[slot]<65535)events[slot]++
    }
    console.debug('[ECC LAN]',level,Number.isSafeInteger(requestId)?area+' · request '+requestId:area,message,Number.isFinite(ms)?Math.round(ms)+' ms':'')
  }
  const trace=(level,message,start)=>window.eccDiagnostic(level,'Browser',message,start===undefined?undefined:performance.now()-start)
  let cleanup,personalRequest,panelEpoch=0
  const light=matchMedia('(prefers-color-scheme: light)')
  el('motionPreview').onclick=e=>e.currentTarget.setAttribute('aria-pressed',String(window.eccNavigation.toggle()))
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

  el('personalDialog').oncancel=e=>{e.preventDefault();closePanel()}
  el('closeAccount').onclick=closePanel
  el('preferences').onsubmit=e=>{
    e.preventDefault()
    personal('Preferences',{avatar:el('picture').value,theme:el('theme').value,compact:el('compact').checked})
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
    const p=profiles.find(profile=>profile.prefix===prefix)
    const name=app==='checks'?'Connection Checks':body.closest('.window')?.dataset.name
    if(!p||!name)return
    let closed=false
    const device=ownerDevice,revision=p.setup.revision
    const live=()=>!closed&&body.isConnected&&device===ownerDevice&&profiles.includes(p)
    const guard=()=>{if(!live()||p.setup.revision!==revision)throw Error('The window or server changed. Reopen the tool to refresh.')}
    const adapter={
      app,owner:isOwner,players:granted(prefix,'players'),commands:granted(prefix,'commands'),chat:granted(prefix,'chat'),live,revision,
      async request(op,args={}){
        guard()
        const data=await browserTask('game',op,prefix,{version:adapter.overview?.version,...args})
        guard()
        if(op==='overview')adapter.overview=data
        return data
      },
      async review(message){
        guard()
        const accepted=await reviewTool(prefix+' · '+message)
        guard()
        return accepted
      },
      async phone(op,args={}){
        guard()
        let reply=await browserTask('phone',op,prefix,args)
        guard()
        if(op==='review'){
          const accepted=await adapter.review(reply.message+'\nApprove within 60 seconds.')
          reply=await browserTask('phone',accepted?'approve':'cancel',prefix,{id:reply.id})
          guard()
        }
        return reply
      },
      async mods(op,args){
        guard()
        const reply=await browserTask('mods',op,prefix,args)
        guard()
        return reply
      }
    }
    renderGameTool(body,name,p,(message,level='INFO')=>record(message,level,p.name),adapter)
    return ()=>{closed=true;body.inert=false;delete body.refreshTool}
  }

  // Project only the fields provided by the authenticated workspace. Discord
  // destinations and provider credentials stay under the host's access checks.
  let discordRead,discordEpoch=0
  function discordProjection(data){
    const channels=data.targets.filter(t=>t.id!=='webhook')
    const messages=data.messages.map(m=>({
      id:JSON.stringify([m.id,m.time,m.author,m.text]),channelId:m.id,
      author:m.author,text:m.text,time:Number.isSafeInteger(m.time)?m.time:Date.parse(m.time)
    }))
    return {connected:data.connected,hasWebhook:data.targets.some(t=>t.id==='webhook'),
      settings:{channels,channelId:channels[0]?.id||''},messages}
  }
  async function discordRequest(op){
    if(!isOwner||!['Get','Connect','Disconnect'].includes(op))throw Error('Owner access required.')
    const change=op!=='Get'
    if(change&&!await reviewTool('Confirm '+op.toLowerCase()+' for the shared Discord bot? This affects all ECC users.'))return
    if(!change&&discordRead)return discordRead
    const epoch=++discordEpoch
    discordRead=browserTask('social',change?'discord-'+op.toLowerCase():'discord-list','',change?{confirmed:true}:{}).then(data=>{
      if(epoch!==discordEpoch||!isOwner)return
      const snapshot=discordProjection(data)
      lan.acceptDiscord(snapshot)
      return snapshot
    }).finally(()=>{if(epoch===discordEpoch)discordRead=null})
    return discordRead
  }
  lan.refreshDiscord=()=>isOwner?discordRequest('Get').catch(()=>note('Discord refresh failed. Check the connection and retry.',true)):null
  lan.discordSend=async(id,text)=>{
    if(!isOwner||!id||!text.trim()||text.length>2000)throw Error('Check the Discord destination and message.')
    const receipt=await browserTask('social','discord-send','',{id,text})
    if(!receipt?.sent)throw Error('Delivery unconfirmed. Check Discord before retrying.')
    lan.refreshDiscord()
  }
  lan.composeDiscordEmbed=(input,channelId)=>{
    if(!isOwner||!channelId)return
    const dialog=add('dialog',document.body,'','edc-dialog edc-large')
    add('h2',dialog,'Send an embed')
    const original=input.value
    const close=integrationApp(dialog,'embeds',{channelId,draft:original,sent(){
      if(input.value===original&&window.eccDiscord.channelId()===channelId){
        input.value=''
        input.dispatchEvent(new Event('input',{bubbles:true}))
      }
      dialog.close()
      note('Embed sent.')
      lan.refreshDiscord()
    }})
    dialog.oncancel=async e=>{e.preventDefault();if(await dialog.canClose())dialog.close()}
    dialog.onclose=()=>{close();dialog.remove()}
    dialog.showModal()
  }
  let providers=[],providerScope,providerRead,providerRevision=0
  async function agentRequest(op,args={}){
    const session=scope
    const authorized=()=>isOwner&&!expired&&session===scope&&account&&ownerDevice&&goodUntil>Date.now()
    if(!authorized())throw Error('Owner access required.')
    if(op==='Chat')return browserTask('social','agents-chat','',{id:args.provider,text:args.prompt})
    if(op==='Save'){
      const p=providers.find(item=>item.provider===args.provider)
      if(providerScope!==session||!p?.revision)throw Object.assign(Error('Refresh provider settings before saving.'),{stale:true})
      const {provider,model,endpoint,clearKey,key=''}=args
      if(p.hasKey&&endpoint!==p.endpoint&&!clearKey&&!key)throw Error('Changing the API server requires clearing or replacing the saved key.')
      const summary='Save '+provider+' for all ECC users?\nModel · '+(model||'None')+
        (endpoint?'\nAPI server · '+endpoint:'')+'\n'+(clearKey?'Remove the saved key.':key?'Store the new key.':'Keep current credentials.')
      if(!await reviewTool(summary))throw Object.assign(Error('Save cancelled. Your changes are still in this form.'),{interrupted:true,reported:true})
      if(!authorized())throw Error('Owner access required.')
      const result=await browserTask('integration','provider-save','',{revision:p.revision,provider,model,endpoint,key,clearKey,confirmed:true})
      if(!result.saved)throw Error('Save unconfirmed. Check the provider settings before retrying.')
      // A read started before this commit cannot supply its new revision.
      providerRevision++
      providerRead=null
      providers=[]
    }else if(op!=='Get')throw Error('Use ECC on the server PC for this operation.')
    let read
    try{
      if(!authorized())throw Error('Owner access required.')
      // The owner projection already contains the model and availability flags
      // used by socialTask. Chat still checks authorization at dispatch.
      if(!providerRead||providerRead.session!==session){
        providerRead={session,revision:providerRevision,request:browserTask('integration','providers')}
      }
      read=providerRead
      const config=await read.request
      if(!authorized()||read.revision!==providerRevision)throw Object.assign(Error('Refresh provider settings before continuing.'),{stale:true})
      providers=config.providers.map(({provider,model,endpoint,revision,hasKey})=>{
        const chatReady=!!model&&!!(['local','hermes'].includes(provider)?endpoint:hasKey)
        return {provider,model,endpoint,revision,hasKey,chatReady,status:chatReady?'Configured':'Not configured'}
      })
      providerScope=session
      return {providers:structuredClone(providers)}
    }catch(error){
      if(op==='Save')throw Object.assign(Error('Saved. Reload before making another change.'),{partial:true,reported:!!(error?.reported||error?.hostReported)})
      throw error
    }finally{if(read&&providerRead===read)providerRead=null}
  }
  lan.socialSection=(body,name)=>{
    if(!isOwner){body.replaceChildren();add('p',body,'Owner access required.');return}
    if(name==='AI Agents')window.eccAgents.mountLan(body,agentRequest)
    else window.eccDiscord.mountLan(body,{
      tabs:['Overview','Manage Replies','Send embed'],request:discordRequest,
      panel:integrationApp,chat:()=>{showLogs('Discord');document.getElementById('message').focus()}
    })
  }
  function modsApp(body,app,prefix){
    return gameApp(body,app,prefix)
  }

  function launchApp(body,app,prefix){
    const p=profiles.find(item=>item.prefix===prefix)
    const log=message=>record(message,'INFO',p.name)
    const view=add('p',body,'Checking saved settings…')
    view.setAttribute('role','status')
    let closed=false
    const task=(family,op,args={})=>browserTask(family,op,prefix,args)
    async function read(){
      if(!isOwner)return {profile:null,launcher:null}
      const [profile,launcher]=await Promise.allSettled([task('manage','profile'),task('launcher','inspect')])
      if(!profile.value&&!launcher.value)throw Error('Check the profile on the host.')
      if(profile.value&&launcher.value&&profile.value.revision!==launcher.value.revision)throw Error('Profile changed during loading.')
      return {profile:profile.value,launcher:launcher.value}
    }
    async function load(){
      try{
        const data=await read()
        if(closed)return
        body.replaceChildren()
        if(app==='java'){
          if(!data.launcher)throw Error('Launcher unavailable.')
          renderGameTool(body,'Java & Memory',p,log,{app:'launcher',launcher:data.launcher,
            reviewHeap:patch=>window.stageLanHeap(p,data.launcher.revision,patch)})
        }else window.renderLanSettings(body,app==='profile'?'Profile Editor':'Server Manager',p,log,{
          ...data,read,task,review:reviewTool,owner:isOwner,verify:granted(prefix,'verify')
        })
      }catch{
        if(closed)return
        body.replaceChildren(view)
        text(view,'Could not confirm the saved settings. Check the profile on the host.')
        add('button',body,'Reload').onclick=()=>{body.replaceChildren(view);load()}
      }
    }
    load()
    return ()=>{closed=true}
  }


  function integrationApp(body,app,compose){
    const status=add('div',body),panel=add('div',body)
    status.setAttribute('role','status')
    let busy=false,closed=false,selectedChannel=compose?.channelId||''
    const button=(parent,label,fn)=>{
      const b=add('button',parent,label)
      b.type='button';b.onclick=fn
      return b
    }
    const windowFrame=body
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
      const started=performance.now(),saving=!!review&&op!=='embed-send'
      function report(state,reason,error){
        if(saving&&window.eccFeedback){
          if(!status.querySelector('.ecc-feedback'))status.replaceChildren()
          window.eccFeedback(status,{state,title:'Save automated replies',reason,started,journal:error?.journal})
        }else text(status,reason)
      }
      try{
        if(review){
          if(saving)report('waiting','Review the changes before saving.')
          if(!await reviewTool(review)||closed){
            if(saving&&!closed)report('interrupted','Review cancelled. No request was sent.')
            return
          }
          report('pending','Waiting for ECC…')
          const result=await browserTask('integration',op,'',{...args,confirmed:true})
          if(closed)return
          if(op==='embed-send'?!result.sent:!result.saved)throw Error()
          if(compose&&op==='embed-send'){compose.sent();return true}
          receipt=op==='embed-send'?'Embed sent.':'Saved.'
          panel.replaceChildren()
        }
        report('pending',receipt+' Refreshing…')
        const data=await browserTask('integration',app,'',{})
        if(closed)return
        panel.replaceChildren()
        if(app==='replies')replies(data)
        else editor(data)
        report('complete',receipt)
        body.scrollTop=0
        return true
      }catch(error){
        if(!closed){
          report(receipt?'partial':error.stale?'stale':error.interrupted?'interrupted':'failed',
            receipt?receipt+' Reload to see the latest settings.':op==='embed-send'?'Delivery unconfirmed. Check Discord before retrying.':
            review?'Save unconfirmed. Review fields and reload to check for changes before retrying.':'Could not refresh. Try again.',error)
          body.scrollTop=0
        }
      }finally{busy=panel.inert=reload.disabled=false}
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
      const response=field(form,manual?'Message · optional':'Message or fallback','response','textarea',rule?.response??compose?.draft,manual?2000:1800)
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
        if(compose){body.requestClose();return}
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



  function feedbackLink(response,family,op,prefix,provider){
    const id=response.headers?.get('X-ECC-Journal-Request')
    if(!lan.state?.canJournal||lan.state.role!=='Owner'||!/^[1-9]\d{0,9}$/.test(id||''))return
    if(family==='integration'&&!prefix&&['reply-save','reply-delete','reply-batch','provider-save'].includes(op)){
      if(response.headers?.get('X-ECC-Journal-Source')==='desktop'){
        if(op!=='provider-save')return 'Discord · Save · request '+id
        if(['hermes','local','grok','claude','codex','chatgpt'].includes(provider))
          return 'AI Agents '+provider+' Save · request '+id
        return
      }
      return 'Browser tools · integration '+op+' · request '+id
    }
    if(/^[a-z0-9_-]{1,32}$/i.test(prefix)&&/^[a-z]+$/.test(family)&&/^[a-z-]+$/.test(op))
      return 'Browser tools · '+family+' '+op+' for ['+prefix+'] · request '+id
  }
  async function browserTask(family,op,prefix='',args={}){
    const device=ownerDevice
    if(!device||!account||goodUntil<=Date.now())throw Error('Refresh your session before continuing.')
    const controller=new AbortController(),start=performance.now()
    activeTasks.add(controller)
    const timeout=setTimeout(()=>controller.abort(),115000)
    const label=family+' · '+op
    trace('DEBUG','Requested '+label)
    try{
      const response=await fetch('/api/workspace',{method:'POST',mode:'same-origin',redirect:'error',cache:'no-store',
        signal:controller.signal,headers:{'Content-Type':'application/json'},
        body:JSON.stringify({family,op,prefix:prefix||'',args,id:crypto.randomUUID(),device})})
      if(device!==ownerDevice)throw Error()
      if(response.status===401||response.status===403)disconnect('Access changed. Sign in again.')
      if(response.status===409&&((family==='integration'&&['providers','provider-save'].includes(op))||(family==='social'&&['agents-list','agents-chat'].includes(op)))){
        throw Object.assign(Error(op==='agents-chat'?'Chat was not confirmed. Check the host Journal and provider connection before retrying.':'Refresh AI Agents and check the host Journal for provider settings errors.'),{hostReported:true,journal:feedbackLink(response,family,op,prefix,args.provider)})
      }
      if(!response.ok)throw Object.assign(Error('Host request interrupted. Check the Journal before retrying.'),{journal:feedbackLink(response,family,op,prefix),hostReported:[503,504].includes(response.status)&&response.headers?.get('X-ECC-Reported')==='1'})
      const data=await response.json()
      if(!data.ok||device!==ownerDevice)throw Error()
      trace('CONTEXT',label+' completed.')
      return data.view
    }catch(error){
      if(error.hostReported){
        trace('CONTEXT','The host declined '+label+'. Check the host Journal.')
        throw error
      }
      trace('CONTEXT',label+' returned no confirmed result. No automatic retry was issued.')
      trace('ERROR',lan.ending?'Access ended during '+label+'. Sign in again and check the current state.':
        label+' interrupted. Refresh and check the current state before retrying.')
      throw Object.assign(Error('Operation unconfirmed. Refresh and check the current state before retrying.'),{reported:true,interrupted:true,journal:error.journal})
    }finally{
      activeTasks.delete(controller)
      clearTimeout(timeout)
      trace('PERF',label,start)
    }
  }
  function add(tag,parent,label='',cls=''){
    const node=document.createElement(tag)
    node.className=cls
    node.textContent=label
    parent.append(node)
    return node
  }
  window.mountLanConfig=(body,row)=>{
    const controller=new AbortController()
    const p=profiles.find(item=>item.prefix===row.prefix)
    const key={prefix:row.prefix,profileRevision:row.configRevision}
    async function call(op,extra={}){
      const start=performance.now()
      trace('DEBUG','Config '+op)
      try{
        const response=await fetch('/api/config',{method:'POST',mode:'same-origin',redirect:'error',cache:'no-store',
          signal:controller.signal,headers:{'Content-Type':'application/json'},
          body:JSON.stringify({...key,op,...extra})})
        if(!response.ok)throw Object.assign(Error('Check the file on the host and reload before retrying.'),{
          stale:response.status===409,journal:feedbackLink(response,'config',op,key.prefix)})
        const data=await response.json()
        if(op==='save'&&data.ok)window.eccProfilesLibrary?.invalidate?.(p)
        trace('CONTEXT','Config '+op+' completed.')
        return data
      }catch(err){
        if(!controller.signal.aborted)trace('ERROR','Config '+op+' unconfirmed.')
        throw err
      }finally{trace('PERF','Config '+op,start)}
    }
    window.renderLanConfig(body,p,call)
    return ()=>controller.abort()
  }
  // Measure paint opportunities independently of status polling. No per-frame I/O.
  const inputDelays=[]
  if(globalThis.PerformanceObserver?.supportedEntryTypes?.includes('event')){
    const observer=new PerformanceObserver(list=>{
      if(!account||document.hidden)return
      for(const event of list.getEntries()){
        if(event.interactionId&&Number.isFinite(event.duration))inputDelays.push(Math.round(event.duration))
      }
      if(inputDelays.length>128)inputDelays.splice(0,inputDelays.length-128)
    })
    observer.observe({type:'event',durationThreshold:16})
  }
  let sampling
  function sample(){
    if(document.hidden||!account||sampling===generation)return
    const epoch=generation
    sampling=epoch
    let first,last,frames=0,slow=0,missed=0,peak=0
    function frame(t){
      if(epoch!==generation||document.hidden){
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
      const reports=Array.from(failures.values())
      failures.clear()
      const sample={frames,slow,elapsed,inputCount,inputP95,missed,peak:Math.round(peak*10)/10,counts}
      if(timingSession!==undefined&&reports.length){
        sample.timingSession=timingSession
        sample.page=Math.floor(performance.timeOrigin)
        reports.forEach(([code,operation,reason,request],i)=>{
          sample['failure'+i]=code;sample['operation'+i]=operation
          sample['reason'+i]=reason;sample['request'+i]=request
        })
      }else Array.from(new Set(reports.map(row=>row[0]))).forEach((code,i)=>sample['failure'+i]=code)
      fetch('/api/timing',{method:'POST',mode:'same-origin',redirect:'error',
        headers:{'Content-Type':'application/json'},body:JSON.stringify(sample)})
        .then(response=>{if(!response.ok)throw Error()})
        .catch(()=>{
          if(epoch!==generation||!account)return
          reports.forEach(queueFailure)
          counts.forEach((n,i)=>events[i]=Math.min(65535,n+events[i]))
          trace('ERROR','Browser timing delivery interrupted. Counts will be included in the next sample.')
        })
    }
    requestAnimationFrame(frame)
  }
  lan.task=browserTask
  lan.request=async(type)=>{
    trace('CONTEXT','Host-only operation unavailable in this browser.')
    throw Error('This action requires the desktop host.')
  }
  lan.account=()=>{closePanel();showPage();personal('Me')};el('personal').onclick=lan.account
  lan.users=()=>{if(lan.state?.canManage)el('manage').click()}
  lan.host=async(op,args={},review)=>{
    if(!lan.state?.canHost||lan.state.role!=='Owner'||expired||Date.now()>=goodUntil)
      throw Error('An active Owner connection is required.')
    return (await post('host',{...args,op},30000,review)).view
  }
  lan.overview=()=>showDashboard()
  lan.fullscreen=()=>document.fullscreenElement?document.exitFullscreen():document.documentElement.requestFullscreen()
  lan.disconnect=async()=>{
    document.body.inert=true
    document.body.style.visibility='hidden'
    try{await post('logout');channel?.postMessage('logout');disconnect()}
    catch{
      document.body.inert=false
      document.body.style.visibility=''
      const retry=document.createElement('dialog')
      retry.className='lanDialog'
      retry.oncancel=e=>e.preventDefault()
      add('p',retry,'Sign-out unconfirmed. Retry before leaving this device.')
      add('button',retry,'Retry sign-out').onclick=()=>{retry.remove();lan.disconnect()}
      for(const node of document.body.children)if(node!==retry)node.hidden=true
      document.body.append(retry);retry.showModal()
    }
  }
  lan.closeHost=()=>{if(isOwner)el('exitDialog').showModal()}
  el('exitCancel').onclick=()=>el('exitDialog').close()
  el('exitRequest').onclick=async()=>{
    el('exitDialog').close()
    if(!isOwner||Date.now()>=goodUntil)return
    try{note((await post('exit-review',{confirm:'review'})).message||'Requested local review.')}
    catch{note('Host review request unconfirmed.',true)}
  }
  // Share desktop windows. Only the transport-specific editors consume redacted projections.
  const mounts=new Map()
  function mount(body,app,prefix=''){
    mounts.get(body)?.()
    mounts.delete(body)
    body.replaceChildren()
    const server=cards.get(prefix)?.server
    if(app==='config'&&server?.configRevision){
      mounts.set(body,window.mountLanConfig(body,server));return
    }
    const permission={manager:'verify',tools:'verify',checks:'verify',items:'commands',vehicles:'commands',modded:'commands'}[app]||app
    if(!ownerDevice||!granted(prefix,permission)||app==='config'||!app){
      add('p',body,'Unavailable for this account or profile. Check access on the server PC.');return
    }
    const fn=['launcher','profile','java','manager'].includes(app)?launchApp:app==='mods'?modsApp:gameApp
    if(app==='manager')app='launcher'
    const clean=fn(body,app,prefix)
    if(typeof clean==='function')mounts.set(body,clean)
  }
  lan.granted=granted
  lan.verifyProfile=async p=>{
    const version=p.setup.revision
    if(!version||!granted(p.prefix,'verify'))throw Error('Refresh profile access before verifying.')
    const result=await browserTask('game','verify',p.prefix,{version})
    if(expired||!granted(p.prefix,'verify')||!profiles.includes(p)||p.setup.revision!==version)throw Error('Profile changed. Verify again.')
    if(!['ready','blocked','mismatch','pending','optional','untested'].includes(result?.severity))throw Error('Offline review unavailable.')
    // Connection Checks receives a status heading and up to 50 redacted findings.
    // Profiles already shows the verdict. Keep the findings as plain text only.
    const facts=Array.isArray(result.facts)?result.facts.slice(0,51):[]
    if(facts[0]==='Profile checked'||facts[0]==='Review profile settings')facts.shift()
    const message=facts.slice(0,50).filter(text=>typeof text==='string'&&text.length<=512&&text.trim()&&!/[\p{Cc}\u2028\u2029]/u.test(text)).join(' · ')
    return {severity:result.severity,message:message||(result.severity==='ready'?'No issues found in the checks performed.':'Review this profile in Verify on the server PC.')}
  }
  lan.openChecks=(body,prefix)=>mount(body,'checks',prefix)
  lan.openTool=(body,p,name)=>{
    if(['Performance','Log Explorer','Server Control'].includes(name))return false
    mount(body,({'Profile Editor':'profile','Config Editor':'config','Java & Memory':'java','Hytale Manager':'special','Fika Headless':'special',
      'Server Manager':'manager','Connection Checks':'checks','Server Commands':'commands','Players':'players','Item Spawner':'items','Vehicle Spawner':'vehicles',
      'Modded Spawner':'modded','Hytale Mods':'mods','Minecraft Mods':'mods','Mods & Workshop':'mods','SPT Mods':'mods','Existing mods':'mods',
      'World Manager':'tools','Save Manager':'tools','Telnet Console':'commands','Palworld Server':'tools'})[name],p.prefix)
    return true
  }
  const drafts=new Map()
  function draftPanel(panel){
    const box=add('details',panel)
    add('summary',box,'Draft · local to this tab')
    const server=add('select',box),draft=add('textarea',box),file=add('input',box)
    server.id='lanDraftServer';draft.id='lanDraft';file.id='lanDraftFile'
    server.setAttribute('aria-label','Draft profile');draft.setAttribute('aria-label','Local draft')
    draft.maxLength=16384;file.type='file';file.accept='.txt'
    for(const prefix of cards.keys())server.add(new Option(prefix,prefix))
    server.onchange=()=>{draft.value=drafts.get(server.value)||''}
    draft.oninput=()=>drafts.set(server.value,draft.value)
    server.onchange()
    file.onchange=async()=>{
      const target=server.value,item=file.files[0]
      file.value=''
      if(!item)return
      try{
        if(item.size>65536)throw Error()
        const value=await item.text()
        if(!box.isConnected||server.value!==target)return
        if(value.includes('\0')||draft.value.length+value.length>draft.maxLength)throw Error()
        draft.value+=value;draft.oninput();note('Appended locally. Nothing was uploaded.')
      }catch{note('Choose a text file that fits the remaining draft space.',true)}
    }
  }
  lan.openSection=(body,name)=>{
    if(name==='Profiles'||name==='Settings')return false
    if(name==='Operations'){
      window.eccOperations.mountLan(body,lan.state,isOwner?(op,args)=>browserTask('manage',op,'',args):null,()=>poll())
      return true
    }
    if(name==='Discord'||name==='AI Agents'){lan.socialSection(body,name);return true}
    return false
  }
  lan.draftPanel=draftPanel
  lan.preferences=async (values,saved)=>{
    // Patch only edited preferences. The account store retains the avatar and
    // any other fields changed in a separate tab since the editor opened.
    const patch={}
    if(values){
      if(values.Theme!==saved?.Theme)patch.theme=values.Theme
      if(values.Compact!==saved?.Compact)patch.compact=values.Compact
    }
    const current=await accountRequest(values?'Preferences':'Me','',patch)
    if(!lan.themeNames.includes(current.theme)||typeof current.compact!=='boolean'||
      Object.keys(patch).some(key=>patch[key]!==current[key]))throw Error('Could not confirm account preferences.')
    if(values){
      previewTheme=''
      savedTheme=current.theme
      lan.applyTheme?.(current.theme)
      document.body.classList.toggle('compact',current.compact)
    }
    return {values:{Theme:current.theme,Compact:current.compact},defaults:{Theme:'ECC Original',Compact:false},revision:account}
  }
  lan.previewTheme=name=>{previewTheme=name===savedTheme?'':name;lan.applyTheme?.(name)}
  lan.themeNames=Array.from(el('theme').options,o=>o.value)
  let scope
  // One outstanding result per profile in this page only. Reloading or
  // changing accounts must never replay a previous user's notification.
  const pendingActions=new Map()
  const readPerformance=(op,args)=>browserTask('performance',op,'',args)
  function snapshot(data){
    if(!data.ecc||!data.username||!Array.isArray(data.servers))return disconnect()
    const next=JSON.stringify([data.username,data.role,data.workspaceDevice,data.timingSession,data.canManage,data.canHost,data.showLogs,data.canJournal,
      data.servers.map(s=>[s.prefix,s.allowed,s.tools,s.canLogs,s.canControl])])
    if(scope&&scope!==next)return disconnect(true)
    scope=next
    timingSession=Number.isSafeInteger(data.timingSession)&&data.timingSession>=0?data.timingSession:undefined
    account=data.username;ownerDevice=data.workspaceDevice;isOwner=data.role==='Owner'&&!!ownerDevice
    lan.performanceRead=isOwner?readPerformance:null
    lan.readJournal=data.canJournal?change=>post('journal',change||{}):null
    window.eccJournalBadge?.(data.canJournal?data.journalUnread:0)
    document.getElementById('openJournal').classList.toggle('available',!!lan.readJournal)
    el('manage').hidden=!data.canManage
    savedTheme=data.theme||'ECC Original'
    goodUntil=Date.now()+8000
    cards.clear()
    for(const server of data.servers){
      cards.set(server.prefix,{server})
      const pending=pendingActions.get(server.prefix)
      if(!pending)continue
      const outcome=server.outcome
      const matches=outcome?.revision===pending.revision&&outcome.action===pending.action
      if(!matches&&Date.now()<pending.until)continue
      pendingActions.delete(server.prefix)
      const state=matches?outcome.state:'unconfirmed'
      const result=server.prefix+' · '+title(pending.action)+' '+state
      const advice=state==='completed'?'.':state==='unconfirmed'?'. Check server status before retrying.':' before dispatch. No command was sent.'
      note(result+advice,state!=='completed')
      trace('CONTEXT','Server action result · '+state)
      if(state==='unconfirmed')trace('ERROR','ECC could not confirm the server action. Review Operations and the current process state before retrying.')
      trace('PERF','Time to observe server action result',pending.start)
    }
    for(const [body,clean] of mounts)if(!body.isConnected&&!profiles.some(p=>p.windows?.some(w=>w.contains(body)))){clean();mounts.delete(body)}
    lan.state=data
    window.eccSettings?.hostChanged?.()
    window.eccOperations.acceptLan?.(data)
    if(resolveReady){resolveReady(data);resolveReady=null;sample()}
    else lan.applySnapshot?.(previewTheme?{...data,theme:previewTheme}:data)
  }
  let awaitingUpdate=false
  function clearHostSettings(){
    if(!lan.state?.hostSettings)return
    lan.state.hostSettings=null
    window.eccSettings?.hostChanged?.()
  }
  async function poll(){
    if(flight)return flight
    clearTimeout(refresh)
    const start=performance.now()
    flight=post('status').then(data=>{
      if(!expired){
        if(performance.now()-start>=6000)throw Error('Server status expired in transit.')
        snapshot(data)
        if(awaitingUpdate&&!expired)note('Reconnected to ECC. Check the installed version in Updates & files.')
        awaitingUpdate=false
      }
      return data
    }).catch(err=>{
      goodUntil=0
      clearHostSettings()
      if(err.updateRestart&&!awaitingUpdate){
        awaitingUpdate=true
        trace('CONTEXT','ECC is restarting for an update. Waiting for the host to reconnect.')
      }
      if(awaitingUpdate)note('ECC is restarting. Reconnecting… If access stays offline, reopen Browser access on the server PC and sign in again.')
      else trace('ERROR','Server status unavailable. Controls paused.')
      lan.statusFailed?.(err)
      if(!lan.state&&!awaitingUpdate)note('Reconnecting to ECC…',true)
      return null
    }).finally(()=>{
      flight=null
      if(!expired&&!document.hidden)refresh=setTimeout(poll,goodUntil?Math.max(100,500-(performance.now()-start)):3000)
    })
    return flight
  }
  let actionSequence=0
  lan.action=async(prefix,action,revision)=>{
    const t=performance.now()
    const operation=['start','stop','restart'].includes(action)?action:'unknown'
    const request=++actionSequence
    const id='web-'+Math.floor(performance.timeOrigin)+' remote.js #'+request+' '+operation+' '
    const s=cards.get(prefix)?.server
    trace('DEBUG',id+'Checking permission and current revision. Attempt 1.')
    if(!s||!s.canControl||operation==='unknown'||!s['can'+title(action)]||!revision||s.revision!==revision||
      document.hidden||goodUntil<=Date.now()||s.allowed&&!s.allowed.includes(action)){
      trace('CONTEXT',id+'Refused locally. No command sent. Refresh the server view and check access.')
      trace('PERF',id+'Refused before delivery. Retries=0',t)
      throw Error('Server state changed. Refresh and retry.')
    }
    let accepted=false
    try{
      const result=await post('action',{prefix,action,revision},30000)
      pendingActions.set(prefix,{action,revision,start:t,until:Date.now()+600000})
      accepted=true
      if(flight)await flight
      if(!await poll())throw Error('Check server status before retrying.')
      trace('CONTEXT',id+'Server action accepted and status refreshed.')
      return result
    }catch(e){
      const state=accepted?'Accepted, but status refresh failed.':'No acceptance confirmed. Delivery unknown.'
      trace('CONTEXT',id+state+' No automatic retry.')
      const detail=id+state+' Open Server overview and verify activity before repeating.'
      // Use the negotiated report instead of also incrementing the generic error counter.
      if(timingSession!==undefined&&window.eccReportServerFailure?.(operation,accepted,request))
        console.debug('[ECC LAN]','ERROR','Browser',detail)
      else trace('ERROR',detail)
      note(state+' Check server activity before retrying.',true)
      // Acceptance survives a failed status read. Keep the matching ticket
      // until a scoped snapshot confirms the outcome or its review expires.
      if(accepted&&(action==='stop'||action==='restart'))throw Object.assign(Error(state),{serverActionAccepted:true})
      throw e
    }finally{trace('PERF',id+'Server action duration. Retries=0',t)}
  }
  document.addEventListener('visibilitychange',()=>{
    if(document.hidden){clearTimeout(refresh);goodUntil=0;clearHostSettings();admin.close();closePanel();el('toolReview').close('cancel')}
    else poll()
  })
  window.addEventListener('pageshow',e=>{if(e.persisted)location.reload()})
  window.addEventListener('pagehide',()=>{expired=true;document.documentElement.hidden=true;clearTimeout(refresh)})
  setInterval(sample,30000)
  document.addEventListener('DOMContentLoaded',poll,{once:true})
  window.eccSessionStartup.elapsed=performance.now()-boot
})()
;globalThis.eccScriptTrace?.('finish','remote.js')
