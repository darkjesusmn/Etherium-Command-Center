'use strict'
;globalThis.eccScriptTrace?.('start','discord.js');
window.eccDiscord=(()=>{
  // Remote names, replies and message bodies only enter text nodes. No links,
  // attachments, markup, tokens or user-provided text go to diagnostics.
  let root,profiles=[],snap,tab=0,busy=false,ready=false
  let view,bar,tabs,state,connection,feedback,overview,config,commands,replyList
  let applied='',frame=0
  let lanAdapter,lanPanel,closePanel
  const names=['Overview','Commands','Manage Replies','Bot Settings']
  const actions=['status','players','start','stop','restart','save','info','version']
  const diagnostics=(level,message,ms)=>window.eccDiagnostic?.(level,'Discord',message,ms)
  const clock=new Intl.DateTimeFormat(undefined,{hour:'2-digit',minute:'2-digit',hourCycle:'h23'})
  const visible=()=>root?.isConnected&&!root.hidden&&!document.hidden
  const node=(parent,tag,cls,text)=>{
    const n=document.createElement(tag)
    if(cls)n.className=cls
    if(text!=null)n.textContent=text
    parent.append(n)
    return n
  }
  const glyph=(n,key)=>n.insertAdjacentHTML('afterbegin',ico(key))
  function btn(parent,label,fn,cls='',icon){
    const b=node(parent,'button',cls,label)
    b.type='button';b.onclick=fn
    if(icon)glyph(b,icon)
    return b
  }
  function field(parent,label,name,type,value=''){
    const check=type==='checkbox'
    const l=node(parent,'label',check?'edc-check':'',check?'':label)
    const n=node(l,['select','textarea'].includes(type)?type:'input')
    n.name=name
    if(n.tagName==='INPUT')n.type=type
    if(check){n.checked=value===true;l.append(label)}
    else n.value=value
    return n
  }
  function card(parent,title,icon,extra=''){
    const section=node(parent,'div','edc-card '+extra)
    glyph(node(section,'h3','',title),icon)
    return section
  }
  function tip(parent,text){return node(parent,'p','',text)}
  function report(text,error=false,save){
    if(!feedback)return
    feedback.classList.toggle('edc-error',error)
    if(save&&window.eccFeedback){
      if(!feedback.querySelector('.ecc-feedback'))feedback.replaceChildren()
      window.eccFeedback(feedback,{title:'Save Discord settings',reason:text,...save})
    }else{
      window.eccFeedback?.(feedback,null)
      feedback.textContent=text
    }
  }
  const base=()=>snap.settings
  const routes=s=>s?.channels?.length?s.channels:s?.channelId?[{id:s.channelId,name:'',commands:true,replies:true}]:[]
  const channelName=row=>discordChannelLabel(row.id)
  let selection=''
  const channelId=()=>selection||snap?.settings.channelId||''
  function activity(){
    if(!root)return
    const on=!!snap?.connected
    state.dataset.online=String(on)
    const interrupted=on&&snap.status&&snap.status!=='Connected'
    state.textContent=interrupted?'Check Discord':on?snap.botName||'Connected':'Disconnected'
    state.dataset.tip=snap?.status||state.textContent
    state.classList.toggle('edc-error',!!interrupted)
    connection.textContent=on?'Disconnect':'Connect'
    connection.disabled=busy||!ready||(!lanAdapter&&!on&&(!snap?.hasToken||!base().channelId))
    for(const b of root.querySelectorAll('[data-write]'))b.disabled=busy||!ready||(on&&!['permissions','replies','connection'].includes(b.dataset.write))
  }
  async function request(op,payload={},out){
    if(busy)return false
    const t=performance.now()
    const saving=op==='Save'
    const status=(text,state='complete',error)=>{
      const save=saving?{state,started:t,journal:error?.journal}:null
      report(text,!!error,save)
      if(out&&save&&window.eccFeedback){
        if(!out.querySelector('.ecc-feedback'))out.replaceChildren()
        window.eccFeedback(out,{...save,title:'Save automated replies',reason:text})
      }else if(out&&error)out.textContent=text
    }
    diagnostics('DEBUG','Preparing Discord operation '+op)
    busy=true;activity()
    status(({ImportClassic:'Reading local classic settings…',Get:'Reading Discord settings…',Save:'Saving Discord settings…',Connect:'Connecting to Discord…',Disconnect:'Disconnecting…',Send:'Sending…'})[op],'pending')
    diagnostics('CONTEXT','Requested '+op)
    try{
      const data=await (lanAdapter?lanAdapter.request(op):window.discordRequest(op,payload))
      if(lanAdapter&&!data){report('');return false}
      if(!data?.settings)throw Error('Discord did not return its current settings.')
      if(config&&['Save','ImportClassic'].includes(op)){config.token.value='';config.webhook.value='';config=null}
      update(data)
      if(payload.replyRules){
        status('Automated replies saved.')
        return true
      }
      if(payload.commandPermissions){
        status(data.settings.commandsEnabled?'Remote command permissions applied.':'Remote commands disabled.')
        return true
      }
      status(({Get:'',ImportClassic:'Imported credentials. Review settings before connecting or enabling notifications.',Save:'Discord settings saved.',Connect:data.connected?'Connected to Discord.':data.status||'Waiting for Discord.',Disconnect:'Disconnected.',Send:'Message sent.'})[op])
      return true
    }catch(e){
      const error=e.message||'Discord could not confirm this request.'
      status(error,e.stale||/revision|changed since|settings changed/i.test(error)?'stale':
        e.interrupted||e.name==='AbortError'?'interrupted':'failed',e)
      diagnostics('CONTEXT',op==='Get'?'The Discord settings could not be refreshed. The displayed values may be outdated.':'ECC could not confirm the Discord result. Check the current state before repeating the action.');diagnostics('ERROR',op+' could not be confirmed. Review bot status and permissions.')
      return false
    }finally{
      busy=false;activity()
      diagnostics('PERF',op+' response time',performance.now()-t)
    }
  }
  function saveButton(parent,label,fn){
    const b=btn(parent,label,fn,'primary','check')
    b.dataset.write=''
    return b
  }
  function update(data){
    if(!data?.settings)return
    if(snap?.connected&&JSON.stringify(snap.channelNames)!==JSON.stringify(data.channelNames))applied=null
    const allowed=new Set(routes(data.settings).map(r=>r.id))
    if(!allowed.has(selection))selection=data.settings.channelId||''
    snap=data;ready=true
    if(visible()&&!frame)frame=requestAnimationFrame(render)
  }
  async function select(i){
    if(lanAdapter&&tab!==i&&lanPanel?.canClose&&!await lanPanel.canClose())return
    diagnostics('DEBUG','Switching Discord panels.')
    tab=i
    for(const [j,b] of [...tabs.children].entries())b.setAttribute('aria-pressed',String(i===j))
    if(ready)render()
    else view.replaceChildren()
    diagnostics('CONTEXT','Opened '+(lanAdapter?lanAdapter.tabs:names)[i])
  }
  function render(){
    frame=0
    if(!visible()||!ready)return
    const started=performance.now()
    try{paintPanel()}
    catch(error){
      applied=null
      diagnostics('ERROR','Could not refresh the Discord panel. Reopen the view to retry.')
      throw error
    }finally{diagnostics('PERF','Updated Discord view',performance.now()-started)}
  }
  // The host reads current profile revisions when sending a save. Reject a click on
  // the old panel between a profile/settings refresh and the next animation frame.
  function panelRevision(){
    return JSON.stringify([snap.settingsRevision||base(),snap.hasToken,snap.hasWebhook,snap.webhookId,snap.webhookNotices,snap.connected,profiles.map(p=>[p.prefix,p.profile,p.setup?.revision])])
  }
  function reviewedPanel(signature){
    const started=performance.now()
    if(signature===panelRevision())return true
    diagnostics('DEBUG','Discord save rejected during the last review check before dispatch.')
    const message='Discord settings, the connection or a server profile changed. Review the refreshed panel before saving. No changes were sent.'
    diagnostics('CONTEXT','ECC kept the current Discord permissions because the reviewed settings changed.')
    diagnostics('ERROR',message)
    report(message,true,{state:'stale',started})
    render()
    diagnostics('PERF','Rejected stale settings and refreshed the Discord panel',performance.now()-started)
    return false
  }
  function paintPanel(){
    if(lanAdapter){
      if(!tab){
        closePanel?.();closePanel=lanPanel=null
        overview??=buildOverview()
        if(view.firstChild!==overview.panel)view.replaceChildren(overview.panel)
        refreshOverview()
      }else if(lanPanel?.dataset.tab!==String(tab)){
        closePanel?.()
        lanPanel=settingsPanel(tab===1?'edc-replies':'edc-embed-editor',lanAdapter.tabs[tab],'editor')
        lanPanel.dataset.tab=tab
        view.replaceChildren(lanPanel)
        closePanel=lanAdapter.panel(lanPanel,tab===1?'replies':'embeds')
      }
      activity()
      return
    }
    const signature=panelRevision()
    if(applied!==signature){
      applied=signature
      config=commands=replyList=null
    }
    const panel=tab===0?(overview??=buildOverview()).panel:
      tab===1?(commands??=buildCommands()):tab===2?(replyList??=buildReplies()):(config??=buildSettings()).panel
    if(view.firstChild!==panel)view.replaceChildren(panel)
    if(tab===0)refreshOverview()
    activity()
  }
  function buildOverview(){
    const panel=document.createElement('div')
    panel.className='edc-overview'
    const botCard=card(panel,'Bot connection','Discord')
    const profile=node(botCard,'div','edc-profile')
    const patch=node(profile,'img','edc-avatar')
    patch.src=document.querySelector('header img').src;patch.alt='Patch'
    const bot=node(profile,'strong')
    const status=tip(botCard,'')
    const webhook=node(botCard,'small')
    const links=node(botCard,'div','edc-line edc-setup-links')
    if(lanAdapter)btn(links,'Send embed',()=>select(2),'primary','send')
    else{
      btn(links,'Setup guide',setupGuide,'primary edc-guide-open','Discord')
      btn(links,'Bot Settings',()=>select(3),'','settings')
    }
    const commandCard=card(panel,lanAdapter?'Discord chat':'Server commands','commands')
    const cmd=node(commandCard,'strong')
    const access=tip(commandCard,'')
    const scope=node(commandCard,'small')
    if(lanAdapter)btn(commandCard,'Open live logs',lanAdapter.chat,'','terminal')
    else btn(commandCard,'Commands',()=>select(1),'','commands')
    const replyCard=card(panel,'Automated replies','editor')
    const reply=node(replyCard,'strong')
    const replyChannels=tip(replyCard,'')
    const ai=node(replyCard,'small')
    btn(replyCard,'Manage Replies',()=>select(lanAdapter?1:2),'','editor')
    return {panel,bot,status,webhook,cmd,access,scope,reply,replyChannels,ai}
  }
  function refreshOverview(){
    const s=base(),channels=routes(s)
    const count=(n,what)=>n+' '+what+(n===1?'':'s')
    const set=(item,value)=>{if(item.textContent!==value)item.textContent=value}
    set(overview.bot,snap.botName||'Discord bot')
    set(overview.status,lanAdapter?(snap.connected?'Connected':'Disconnected'):snap.status||(snap.hasToken?'Connect to start receiving messages.':'Add a bot token and channel in Bot Settings.'))
    set(overview.webhook,snap.hasWebhook?'Webhook configured':'No webhook configured')
    if(lanAdapter){
      set(overview.cmd,count(channels.length,'bot channel'))
      set(overview.access,channels.map(c=>c.name||c.id).join(' · ')||'No bot channels configured.')
      set(overview.scope,'Choose a destination in Live logs to read or send messages.')
      set(overview.reply,'Reply library')
      set(overview.replyChannels,'Review triggers, channels and responses.')
      set(overview.ai,'Manage bot credentials and command permissions on the server PC.')
      return
    }
    set(overview.cmd,s.commandsEnabled?'Enabled · '+s.commandPrefix:'Disabled')
    set(overview.access,s.commandsEnabled?count(s.allowedUsers.length,'permitted user')+' · '+count(s.prefixes.length,'server')+' · '+count(s.allowedCommands.length,'action'):'Remote server control is off.')
    set(overview.scope,'Command routing · '+count(channels.filter(r=>r.commands).length,'channel'))
    const enabled=s.replies.filter(r=>r.enabled)
    set(overview.reply,enabled.length+' of '+s.replies.length+' enabled')
    set(overview.replyChannels,'Reply routing · '+count(channels.filter(r=>r.replies).length,'channel'))
    set(overview.ai,'AI replies · '+enabled.filter(r=>r.ai).length+' enabled')
  }
  function embedCard(parent,embed){
    const card=node(parent,'div','edc-embed')
    const color=Number.isInteger(embed.color)?'#'+embed.color.toString(16).padStart(6,'0'):embed.color
    if(/^#[a-f0-9]{6}$/i.test(color))card.style.borderLeftColor=color
    function art(value,cls){
      if(value==='patch'){
        const img=node(card,'img',cls)
        img.src='/branding/patch.png';img.alt='Patch'
      }else if(value)node(card,'small','','External '+(cls==='edc-thumb'?'thumbnail':'image')+' · visible in Discord')
    }
    art(embed.thumbnail,'edc-thumb')
    if(embed.title)node(card,'strong','',embed.title)
    if(embed.description)node(card,'div','edc-text',embed.description)
    if(embed.fields?.length){
      const grid=node(card,'div','edc-embed-fields')
      for(const f of embed.fields.slice(0,25)){
        const section=node(grid,'div',f.inline?'':'edc-wide')
        node(section,'b','',f.name)
        node(section,'div','edc-text',f.value)
      }
    }
    art(embed.image,'edc-art')
    if(embed.footer)node(card,'small','',embed.footer.text??embed.footer)
  }
  function message(parent,m){
    const line=node(parent,'div','edc-bubble')
    const author=m.author||'Discord'
    if(m.own){
      const patch=node(line,'img','edc-avatar')
      patch.src=document.querySelector('header img').src;patch.alt='Patch'
    }else node(line,'span','edc-avatar',Array.from(author)[0]?.toUpperCase())
    const body=node(line,'div')
    node(body,'b','edc-name',author)
    if(m.bot||m.own)node(body,'span','edc-bot',m.own?'ECC':'BOT')
    if(Number.isFinite(m.time)){
      const t=node(body,'time','',clock.format(m.time))
      t.dataset.tip=new Date(m.time).toLocaleString()
    }
    const embeds=Array.isArray(m.embeds)?m.embeds:m.embed?[m.embed]:[]
    if(m.text||!embeds.length)node(body,'div','edc-text',m.text||'No text content')
    for(const embed of embeds.slice(0,10))if(embed)embedCard(body,embed)
    return line
  }
  function selectChannel(id){
    if(!snap||!routes(base()).some(route=>route.id===id))return false
    if(selection===id)return true
    selection=id
    window.dispatchEvent(new CustomEvent('ecc-discord-channel',{detail:id}))
    diagnostics('CONTEXT','Changed the Discord destination in Live Logs.')
    return true
  }
  function settingsPanel(cls,title,icon){
    const panel=document.createElement('div')
    panel.className='edc-card '+cls
    glyph(node(panel,'h3','',title),icon)
    if(snap.connected&&cls==='edc-settings')tip(panel,'Saving a token or channel change checks access before switching the connected bot. A failed check leaves your connection unchanged.')
    else if(!lanAdapter&&!base().channelId&&cls!=='edc-settings')tip(panel,'Save a channel ID in Bot Settings before saving changes here.')
    return panel
  }
  let guideStep=0
  function setupGuide(){
    const steps=[
      ['Create your bot',[
        'Start with one Discord server you manage and one ordinary text channel. A private #ecc-test channel keeps the first messages away from players.',
        'Open the Discord Developer Portal. Choose New Application, enter a name such as Patch, accept the terms and select Create.',
        'Already have an ECC bot? Select its existing application. If ECC already has a saved token, keep it. You can jump ahead using the step menu.'
      ]],
      ['Let the bot read messages',[
        'In the developer portal, select your application and open Bot. Under Privileged Gateway Intents, turn on Message Content Intent and save changes. If Discord requires approval, complete that process first.',
        'The bot token is its password. When ready to paste it into ECC, use the Token section on the Bot page. For a new token, choose Reset Token, confirm and copy it. Resetting invalidates the previous token everywhere.',
        'Keep the token private. Only paste it into Bot token on the ECC desktop. Never paste it into Discord, a support message or the browser preview. If it leaks, reset it and replace the saved token.'
      ]],
      ['Invite the bot',[
        'Open Installation. Enable Guild Install, which lets you add the bot to a server. Choose Discord Provided Link for the install link.',
        'Under Default Install Settings → Guild Install, add the bot scope. Grant View Channels, Read Message History and Send Messages. For rich cards and Patch artwork, also grant Embed Links and Attach Files. Leave Administrator off.',
        'Save changes. Copy the install link, open it in your browser, choose Add to Server, select your server and authorize. Ask a server manager if your server is missing.',
        'In Discord, check the channel permissions for the bot. Private channels need explicit access. Seeing the bot offline is normal until ECC connects.'
      ]],
      ['Choose a channel',[
        'In the Discord desktop app, open User Settings → Advanced and turn on Developer Mode.',
        'Right-click your test text channel and choose Copy Channel ID. This is the long number for the channel, distinct from the server ID and bot ID.',
        'Open Bot Settings in ECC. Paste the number into Primary channel ID. Channel name is an optional friendly label. Enable Replies for automatic responses and Server & shift notices for startup and shutdown announcements.',
        'Leave Commands off for the first chat test. To limit announcements to particular game servers, expand Notice and command scope. An empty selection covers all profiles.'
      ],'channelId','Go to Primary channel ID'],
      ['Save and connect',[
        'In Bot Settings, paste the token from the portal into Bot token. If the field says Stored, leave it blank to keep the existing token. Leave Command prefix at ! for a new bot.',
        'Skip the webhook and AI fields for now. A webhook is optional for outgoing notices. It cannot read chat. Turn on Connect bot when ECC starts if you want automatic sign-in.',
        'Choose Save settings, then Connect at the top of Discord. Look for your bot name and the Disconnect button. Saving alone does not start the connection.',
        'While connected, save bot changes to verify and switch channels. Commands and Manage Replies take effect without a reconnect.'
      ],'token','Go to Bot token'],
      ['Test both directions',[
        'Open Discord in Live Logs and choose the test channel. Type “Hello from ECC” and send it. Check that the bot posted the message in Discord.',
        'From your own Discord account, type “Hello from Discord” in the same channel. Wait for ECC to poll, then check Live Logs for your reply. This guide never sends messages itself.',
        'Optional test · In Manage Replies choose Add reply. Set Trigger to ecc ping, Match to Exact message and Message to Pong! Enable the rule and save. Send a new ecc ping from Discord in a channel with Replies enabled.',
        'For remote administration, open Commands separately. Start with your own Discord user ID, one profile, one channel and status only. Review the permissions before allowing actions that disconnect players.'
      ]]
    ]
    const d=node(root,'dialog','edc-dialog edc-setup')
    d.setAttribute('aria-labelledby','edc-guide-title')
    d.onclose=()=>d.remove()
    const head=node(d,'div','edc-line')
    const patch=node(head,'img','edc-avatar')
    patch.src=document.querySelector('header img').src;patch.alt='Patch'
    node(head,'h2','','Discord bot setup').id='edc-guide-title'
    node(head,'i')
    btn(head,'Close',()=>d.close())
    const picker=node(d,'select')
    picker.setAttribute('aria-label','Setup step')
    steps.forEach(([name],i)=>picker.add(new Option((i+1)+' / '+steps.length+' · '+name,i)))
    const body=node(d,'section')
    const controls=node(d,'div','edc-line')
    function show(index){
      const start=performance.now()
      try{
        guideStep=index;picker.selectedIndex=index
        diagnostics('DEBUG','Displaying Discord setup step '+(index+1)+'.')
        const [,instructions,target,label]=steps[index]
        body.replaceChildren();controls.replaceChildren()
        node(body,'small','',nativeProfiles?
          [snap.hasToken?'Token stored':'No saved token',base().channelId?'Channel saved':'No primary channel',snap.connected?'Connected':'Disconnected'].join(' · '):
          'Simulation only · Use the ECC desktop app for a real token and connection.')
        if(index<3){
          const url='https://discord.com/developers/applications'
          const link=node(body,'a','','Open Discord Developer Portal ↗')
          link.href=url;link.target='_blank';link.rel='noopener noreferrer'
          node(body,'code','',url)
        }
        const list=node(body,'ol')
        for(const line of instructions)node(list,'li','',line)
        const help=node(body,'details')
        node(help,'summary','','Troubleshooting')
        for(const line of [
          'Connect unavailable · Save a bot token and primary channel ID. Application IDs and client secrets cannot sign the bot in.',
          'Access denied · Check the bot is in the right Discord server and can view, read and send in every configured channel. Check channel-specific overrides.',
          'Blank messages · Check Message Content Intent in the portal. Reconnect after changing it and send a fresh message.',
          'No reply · Check the channel’s Replies switch, the rule’s channel, exact spelling and cooldown. Messages starting with the command prefix are reserved.',
          'No shift notices · Enable Server & shift notices on the primary channel. Check automatic connection for the next ECC startup.'
        ])tip(help,line)
        body.scrollTop=0
        btn(controls,'Back',()=>show(index-1)).disabled=!index
        node(controls,'i')
        if(target&&!snap.connected)btn(controls,label,()=>{
          d.close();select(3)
          const input=root.querySelector('.edc-settings [name="'+target+'"]')
          input?.focus();input?.scrollIntoView({block:'center'})
        })
        if(index===steps.length-1)btn(controls,'Finish',()=>{guideStep=0;d.close()},'primary')
        else btn(controls,'Next',()=>show(index+1),'primary')
        diagnostics('CONTEXT','Opened '+steps[index][0]+' in the Discord setup guide.')
      }catch(error){diagnostics('ERROR','Could not display the Discord setup step.');throw error}
      finally{diagnostics('PERF','Rendered Discord setup step',performance.now()-start)}
    }
    picker.onchange=()=>show(picker.selectedIndex)
    show(guideStep);d.showModal()
  }
  function buildSettings(){
    const signature=applied
    const panel=settingsPanel('edc-settings','Bot Settings','settings')
    const intro=node(panel,'div','edc-line edc-setup-links')
    btn(intro,'Setup guide',setupGuide,'primary edc-guide-open','Discord')
    node(intro,'small','','First time? Start with a bot token and one text channel.')
    const grid=node(panel,'div','edc-grid')
    const webhook=field(grid,snap.hasWebhook?'Webhook saved · replace URL':'No saved webhook · URL','webhook','password')
    if(snap.hasWebhook){
      const dest=node(webhook.parentElement,'small','edc-destination')
      node(dest,'span','',discordChannelLabel('webhook'))
      if(/^\d{15,20}$/.test(snap.webhookId))node(dest,'code','','https://discord.com/api/webhooks/'+snap.webhookId+'/••••••')
    }
    const webhookName=field(grid,'Webhook channel name · optional','webhookName','text',base().webhookName||'')
    webhookName.maxLength=100
    webhookName.placeholder='For webhook-only delivery, e.g. server-news'
    webhook.oninput=()=>{if(webhook.value.trim()&&webhookName.value===base().webhookName)webhookName.value=''}
    const auto=field(grid,'Connect bot when ECC starts','connectOnStartup','checkbox')
    auto.checked=!!base().connectOnStartup
    const fallback=field(grid,'Use webhook for channel notices if startup connection fails','webhookFallback','checkbox')
    fallback.checked=!!base().webhookFallback
    webhook.autocomplete='new-password'
    webhook.placeholder=snap.hasWebhook?'Stored · leave blank to keep':'Optional HTTPS Discord webhook'
    const removeHook=field(grid,'Remove webhook','clearWebhook','checkbox')
    removeHook.parentElement.hidden=!snap.hasWebhook
    removeHook.onchange=()=>{if(removeHook.checked)webhook.value='';webhook.disabled=removeHook.checked}
    const notices=field(grid,'Send lifecycle notices for all current profiles to webhook','webhookNotices','checkbox')
    notices.checked=!!snap.webhookNotices
    if(!snap.hasToken&&!snap.hasWebhook&&!base().channelId)saveButton(panel,'Import classic Discord settings',()=>request('ImportClassic'))
    const token=field(grid,snap.hasToken?'Bot token saved · replace token':'No saved bot token · add token','token','password')
    for(const input of [token,webhook]){
      input.spellcheck=false
      const toggle=btn(input.parentElement,'Show new entry',()=>{
        input.type=input.type==='password'?'text':'password'
        toggle.textContent=input.type==='password'?'Show new entry':'Hide new entry'
      },'edc-toggle')
      toggle.hidden=true
      const mask=()=>{input.type='password';toggle.textContent='Show new entry';toggle.hidden=!input.value}
      input.addEventListener('input',()=>{toggle.hidden=!input.value})
      input.parentElement.addEventListener('focusout',e=>{if(!input.parentElement.contains(e.relatedTarget))mask()})
    }
    token.autocomplete='new-password'
    token.spellcheck=false
    token.placeholder=snap.hasToken?'Stored · leave blank to keep':'Paste the Discord bot token'
    const clear=field(grid,'Remove the saved bot token','clearToken','checkbox')
    clear.parentElement.hidden=!snap.hasToken
    clear.onchange=()=>{if(clear.checked)token.value='';token.disabled=clear.checked}
    const prefix=field(grid,'Command prefix','commandPrefix','text',base().commandPrefix)
    grid.prepend(token.parentElement,clear.parentElement,prefix.parentElement,auto.parentElement)
    prefix.maxLength=4
    tip(panel,'Discord requires View Channel, Read Message History and Send Messages. Enable Message Content Intent for the bot to read chat, commands and triggers.')
    tip(panel,'Saved tokens are protected by this Windows account. Saving does not connect the bot.')
    const line=node(panel,'div','edc-line')
    glyph(node(line,'h3','','Channel routing'),'Discord')
    node(line,'i')
    const add=btn(line,'Add channel',()=>addRoute({}), '','plus')
    const host=node(panel,'div','edc-routes')
    const rows=[]
    function limit(){add.disabled=rows.length>=8}
    function addRoute(r){
      if(rows.length>=8)return
      const main=!rows.length
      const row=node(host,'div','edc-route')
      const destination=node(row,'strong','edc-destination')
      const top=node(row,'div','edc-grid')
      const id=field(top,main?'Primary channel ID':'Channel ID',main?'channelId':'routeId','text',r.id||'')
      id.inputMode='numeric';id.placeholder='15–20 digits';id.maxLength=20
      const label=field(top,'Channel name · optional','routeName','text',r.name||'')
      label.maxLength=64
      const refreshLabel=()=>{
        const name=(snap.channelNames?.[id.value]||label.value||'').trim().replace(/^#+/,'')
        destination.textContent=(name?'#'+name:main?'Primary channel':'Channel')+' · '+(id.value||'ID required')
      }
      id.oninput=label.oninput=refreshLabel
      refreshLabel()
      const flags=node(row,'div','edc-line')
      const commands=field(flags,'Commands','routeCommands','checkbox',r.commands)
      const replies=field(flags,'Replies','routeReplies','checkbox',r.replies)
      const notices=field(flags,main?'Server & shift notices':'Server notices','routeNotices','checkbox',r.notices)
      const scope=node(row,'details')
      const summary=node(scope,'summary')
      const choices=node(scope,'div','edc-line')
      const list=new Map(profiles.map(p=>[p.prefix,p.profile+' ['+p.prefix+']']))
      for(const key of r.prefixes||[])if(!list.has(key))list.set(key,key+' · missing profile')
      const checks=Array.from(list,([key,name])=>{
        const box=field(choices,name,'routePrefixes','checkbox',r.prefixes?.includes(key))
        box.value=key
        return box
      })
      function selected(){return checks.filter(b=>b.checked).map(b=>b.value)}
      const count=()=>{summary.textContent='Notice and command scope · '+(selected().join(', ')||'All profiles')}
      choices.onchange=count;count()
      tip(scope,'Leave all unchecked for all profiles. Global command permissions still apply.')
      const get=()=>({id:id.value.trim(),name:label.value.trim(),commands:commands.checked,replies:replies.checked,notices:notices.checked,prefixes:selected()})
      rows.push(get)
      if(!main){
        node(flags,'i')
        btn(flags,'Remove',()=>{row.remove();rows.splice(rows.indexOf(get),1);limit()},'edc-remove','trash')
      }
      limit()
    }
    for(const r of routes(base()))addRoute(r)
    if(!rows.length)addRoute({commands:true,replies:true})
    tip(panel,'Up to eight channels. Enable notices on the primary channel for Patch’s on-shift and off-shift messages. Profile filters apply to game notices. Additional channels load history on their first poll.')
    glyph(node(panel,'h3','','Local AI replies'),'editor')
    const model=field(panel,'Ollama model · optional','aiModel','text',base().aiModel||'')
    model.placeholder='Name of an installed local model';model.maxLength=128
    const instructions=field(panel,'AI instructions','aiInstructions','textarea',base().aiInstructions||'')
    instructions.maxLength=1200;instructions.rows=3
    tip(panel,'Only rules marked AI send the triggering message, instructions and expanded fallback to the local model. ECC sends the fallback if generation fails. Never put secrets here.')
    tip(panel,'Saving approves the current versions of all selected command profiles.')
    const actions=node(panel,'div','edc-line')
    const save=saveButton(actions,'Save settings',async()=>{
      if(!reviewedPanel(signature))return
      const channels=rows.map(get=>get()),channelId=channels[0].id,commandPrefix=prefix.value.trim()
      const aiModel=model.value.trim(),aiInstructions=instructions.value.trim()
      const ids=new Set(channels.map(c=>c.id))
      if((channels.length!==1||channelId||token.value.trim()||snap.hasToken&&!clear.checked)&&channels.some(c=>!/^\d{15,20}$/.test(c.id)))return report('Enter a 15–20 digit Discord ID for every channel.',true)
      if(ids.size!==channels.length)return report('Each route needs a unique channel ID.',true)
      if(base().replies.some(r=>r.channelId&&!ids.has(r.channelId)))return report('Move the affected replies to another channel in Manage Replies before removing this destination.',true)
      if(aiModel&&(!/^\w[\w.:/-]*$/.test(aiModel)||/cloud/i.test(aiModel)))return report('Enter a valid local Ollama model name.',true)
      if(!aiModel&&base().replies.some(r=>r.ai&&r.enabled))return report('Disable AI generation on active replies before removing the model.',true)
      if(!/^[!?.$+/#~%&*:\-]{1,4}$/.test(commandPrefix))return report('Use 1–4 characters from ! ? . $ - + / # ~ % & * :',true)
      const payload={expectedRevision:snap.settingsRevision,settings:{...base(),channelId,commandPrefix,channels,aiModel,aiInstructions,connectOnStartup:auto.checked,webhookFallback:auto.checked&&fallback.checked&&!notices.checked},clearToken:clear.checked}
      payload.clearWebhook=removeHook.checked
      payload.settings.webhookName=webhookName.value.trim()
      payload.webhookNotices=notices.checked
      if(webhook.value.trim())payload.webhook=webhook.value.trim()
      if(token.value.trim())payload.token=token.value.trim()
      await request('Save',payload)
    })
    save.dataset.write='connection'
    return {panel,token,webhook}
  }
  function buildCommands(){
    const signature=applied,revision=snap.settingsRevision
    const s=base(),panel=settingsPanel('edc-commands','Server command permissions','commands')
    const enabled=field(panel,'Allow remote server commands','commandsEnabled','checkbox',s.commandsEnabled)
    const users=field(panel,'Permitted Discord user IDs only · roles do not grant access','allowedUsers','textarea',s.allowedUsers.join('\n'))
    users.placeholder='One user ID per line or comma separated'
    users.rows=2
    const grid=node(panel,'div','edc-grid')
    const pick=(title,icon,name,items,allowed)=>{
      const group=card(grid,title,icon)
      return items.map(([id,label])=>{
        const box=field(group,label,name,'checkbox',allowed.includes(id))
        box.value=id
        return box
      })
    }
    const servers=pick('Approved profiles','cpu','prefixes',profiles.map(p=>[p.prefix,p.profile+' ['+p.prefix+']']),s.prefixes)
    if(!servers.length)tip(grid.firstChild,'Add a server profile before enabling commands.')
    const allowed=pick('Allowed commands','terminal','allowedCommands',actions.map(k=>[k,s.commandPrefix+(profiles[0]?.prefix||'MC')+' '+k]),s.allowedCommands)
    tip(panel,'Each permitted user can use every selected command on every approved profile. Stop and restart disconnect players. Players uses the last confirmed roster for 30 seconds.')
    const destinations=routes(s)
    const channels=pick('Command channels','Discord','commandChannel',destinations.map(r=>[r.id,channelName(r)]),destinations.filter(r=>r.commands).map(r=>r.id))
    tip(panel,'Save permissions to apply changes immediately and approve the selected profile versions. The bot stays connected. Channel profile filters still apply.')
    const selected=controls=>controls.filter(c=>c.checked).map(c=>c.value)
    const save=saveButton(node(panel,'div','edc-line'),'Save permissions',()=>{
      if(!reviewedPanel(signature))return
      const allowedUsers=[...new Set(users.value.split(/[\s,]+/).filter(Boolean))]
      const prefixes=selected(servers),allowedCommands=selected(allowed)
      if(allowedUsers.some(id=>!/^\d{15,20}$/.test(id)))return report('User IDs must each be 15–20 digits.',true)
      if(enabled.checked&&(!allowedUsers.length||prefixes.length&&!allowedCommands.length))return report('Choose users and at least one action for selected servers. Leave servers empty for help only.',true)
      const ids=selected(channels)
      if(enabled.checked&&!ids.length)return report('Choose at least one channel for remote commands.',true)
      request('Save',{commandPermissions:true,expectedRevision:revision,settings:{...s,commandsEnabled:enabled.checked,allowedUsers,prefixes,allowedCommands,
        channels:destinations.map(r=>({...r,commands:ids.includes(r.id)}))}})
    })
    save.dataset.write='permissions'
    return panel
  }
  const builtinGroups=[
    ['Announcements & help',{online:'On shift',offline:'Off shift',help:'Command list and usage',cooldown:'Command cooldown'}],
    ['Server lifecycle',{start:'Starting',stop:'Stopped',restart:'Restarted',save:'Save sent',Joinable:'Ready to join',ReadyTimeout:'Readiness timed out',RestartWarning:'Scheduled restart warning'}],
    ['Status & results',{status:'Online status',players:'Player count and roster',info:'Server information',version:'Game version',offlineStatus:'No managed process',launcherPending:'Waiting for launcher exit',unknownPlayers:'No recent player count',error:'Request failed or unconfirmed'}],
    ['Command acknowledgements',Object.fromEntries(['start','stop','restart','save','status','players','info','version'].map(v=>['received_'+v,'Received · '+v]))]
  ]
  function defaultExample(key){
    if(key.startsWith('received_'))return '[RECEIVED] Alex · '+key.slice(9)+' command received for Example Server.'
    return ({
      online:'[ON SHIFT] I am back on the radio at ECC, settling in at the command desk.',
      offline:'[OFF SHIFT] I am signing off the radio from ECC for now.',
      help:'Use '+base().commandPrefix+'PREFIX command with a space to identify the server.',
      cooldown:'MC start is on cooldown. Try again in 10 s.',
      start:'[STARTING] Example Server is starting.',
      stop:'[STOPPED] Example Server stopped safely.',
      restart:'[STARTING] Example Server process relaunched after restart.',
      save:'[OK] I sent the save request for Example Server.',
      Joinable:'[MC] [JOINABLE] Server is ready to join.',
      ReadyTimeout:'[MC] Startup readiness timed out. Check ECC before connecting.',
      RestartWarning:'[MC] Scheduled restart in 5 minutes.',
      status:'[STATUS] Example Server is running · Players: 2.',
      players:'[PLAYERS] Example Server · Alex, Taylor',
      info:'MC · Example Server · Minecraft',
      version:'MC · Minecraft 1.21',
      offlineStatus:'[STATUS] MC has no running process managed by this ECC desktop.',
      launcherPending:'[STATUS] MC is offline. ECC is waiting for the launcher to exit before allowing another start.',
      unknownPlayers:'[PLAYERS] Example Server has no recent player count. Refresh Players in ECC.',
      error:'[ERROR] MC request unconfirmed. Review the saved profile and Discord permissions in ECC.'
    })[key]
  }
  function editVariants(key,title){
    const old=base(),revision=snap.settingsRevision,templates={...old.templates}
    const d=node(root,'dialog','edc-dialog edc-variants')
    d.onclose=()=>d.remove()
    node(d,'h2','',title+' · Rotating replies')
    const form=node(d,'form')
    if(old.templates?.[key]&&!old.templates[key].includes('{message}'))
      tip(form,'The event override currently replaces these lines. Restore the event default or include {message} there to hear the rotation.')
    tip(form,'ECC chooses a main line and a separate character line. Edits to a slot apply across game themes. Leave unchanged slots at their game defaults.')
    const game=field(form,'Preview game wording','game','select')
    for(const name of ['','Minecraft','Hytale','ProjectZomboid','7DaysToDie','Palworld','Satisfactory','Valheim','SPT'])game.add(new Option(name||'Generic server',name))
    game.parentElement.hidden=key==='online'||key==='offline'
    const list=node(form,'div','edc-variant-list')
    const error=node(form,'p','edc-error'),actions=node(form,'div','edc-line')
    const reset=btn(actions,'Reset all lines',()=>{
      for(const id of Object.keys(templates))if(id.startsWith(key+':'))delete templates[id]
      paint()
    })
    node(actions,'i')
    btn(actions,'Cancel',()=>d.close())
    const save=btn(actions,'Save lines',null,'primary')
    save.type='submit'
    let sets=[],ticket=0
    function paint(){
      list.replaceChildren()
      for(const set of sets){
        const slot=(pool,lines,label)=>{
          const group=node(list,'details','edc-builtin')
          group.open=pool==='line'
          node(group,'summary','',label+' · '+lines.length)
          lines.forEach((original,index)=>{
            const id=[key,set.event,pool,index].join(':')
            const row=node(group,'div','edc-variant')
            const input=field(row,'Line '+(index+1),id,'textarea',templates[id]??original)
            input.rows=3;input.maxLength=1500;input.required=true
            const clear=btn(row,'Reset',()=>{input.value=original;input.oninput()})
            const hint=node(row,'small','',original)
            input.oninput=()=>{
              if(input.value===original)delete templates[id]
              else templates[id]=input.value
              clear.disabled=hint.hidden=input.value===original
              input.setCustomValidity(input.value.trim()?'':'Enter text or reset this line.')
            }
            input.oninput()
          })
        }
        slot('line',set.lines,set.event.replaceAll('_',' ')+' · Main lines')
        if(set.readiness)tip(list,'ECC adds “'+set.readiness+'” after the main line.')
        for(const [pool,lines] of Object.entries(set.asides))slot(pool,lines,'Character lines · '+pool)
      }
    }
    async function load(){
      const current=++ticket
      reset.disabled=save.disabled=true
      error.textContent=''
      list.textContent='Reading original ECC wording…'
      try{
        const result=await window.discordRequest('Variants',{key,game:game.value})
        if(ticket!==current||!d.open)return
        if(!result?.variants?.length)throw Error()
        sets=result.variants
        paint()
        reset.disabled=save.disabled=false
      }catch{
        if(ticket!==current)return
        list.textContent=''
        error.textContent='Could not read rotating replies. Reopen this event in the desktop app.'
        diagnostics('ERROR','Could not load original Discord wording.')
      }
    }
    game.onchange=load
    form.onsubmit=async e=>{
      e.preventDefault()
      if(busy||!ready||save.disabled)return
      if(revision?revision!==snap.settingsRevision:JSON.stringify(base())!==JSON.stringify(old)){error.textContent='Settings changed. Reopen these lines.';return}
      if(await request('Save',{replyRules:true,expectedRevision:revision,settings:{...old,templates}},error))d.close()
    }
    d.showModal()
    load()
  }
  function editBuiltin(key,title){
    const old=base(),revision=snap.settingsRevision,d=node(root,'dialog','edc-dialog')
    d.onclose=()=>d.remove()
    node(d,'h2','',title)
    const form=node(d,'form')
    tip(form,'Default example · '+defaultExample(key))
    const text=field(form,'Message','template','textarea',old.templates?.[key]||'{message}')
    text.maxLength=2000;text.rows=5
    tip(form,'{message} keeps the original ECC response, including live details and rotating wording. Replace it to use only your own text.')
    if(!['online','offline','help','cooldown'].includes(key))tip(form,'Use {prefix} for the server and {command} for the action. {requester} identifies a Discord requester when available.')
    tip(form,'Keep status and readiness details accurate. If expansion exceeds 2,000 characters ECC sends the original response.')
    const error=node(form,'p','edc-error'),line=node(form,'div','edc-line')
    btn(line,'Restore default',()=>{text.value='{message}'})
    node(line,'i')
    btn(line,'Cancel',()=>d.close())
    const submit=btn(line,'Save reply',null,'primary')
    submit.type='submit';submit.dataset.write='replies'
    form.onsubmit=async e=>{
      e.preventDefault()
      if(busy||!ready)return
      if(revision?revision!==snap.settingsRevision:JSON.stringify(base())!==JSON.stringify(old)){error.textContent='Settings changed. Reopen this reply.';return}
      const value=text.value.trim()
      if(!value){error.textContent='Enter a message or restore the default.';return}
      const templates={...old.templates}
      if(value==='{message}')delete templates[key]
      else templates[key]=value
      if(await request('Save',{replyRules:true,expectedRevision:revision,settings:{...old,templates}},error))d.close()
    }
    d.showModal()
  }
  function buildReplies(){
    const panel=settingsPanel('edc-replies','Automated replies','editor')
    const s=base()
    node(panel,'h3','','Built-in ECC replies')
    tip(panel,'Edit the response for any event. Defaults use the original ECC wording and current server details.')
    for(const [group,entries] of builtinGroups){
      const section=node(panel,'details','edc-builtin')
      section.open=group==='Announcements & help'
      node(section,'summary','',group+' · '+Object.keys(entries).length)
      for(const [key,title] of Object.entries(entries)){
        const row=node(section,'div','edc-default'),copy=node(row,'div','edc-copy')
        node(copy,'strong','',title)
        node(copy,'small','',s.templates?.[key]||'Default example · '+defaultExample(key))
        btn(row,'Edit',()=>editBuiltin(key,title),'','editor').dataset.write='replies'
        if(key.startsWith('received_')||['online','offline','start','stop','restart','save','players','status','error'].includes(key)){
          const edits=Object.keys(s.templates||{}).filter(id=>id.startsWith(key+':')).length
          btn(row,'All lines'+(edits?' · '+edits+' edited':''),()=>editVariants(key,title),'edc-lines').dataset.write='replies'
        }
      }
    }
    const revision=snap.settingsRevision
    window.eccReplies.mount(panel,{
      rules:s.replies,targets:routes(s).map(r=>({id:r.id,name:channelName(r)})),
      nativeExport:revision&&nativeProfiles?ids=>window.discordRequest('ExportReplies',{ids,expectedRevision:revision}):null,
      edit:r=>editor(r),remove:r=>editor(r,true),
      save:async(_,replies)=>{
        if(busy||!ready||revision!==snap.settingsRevision||!panel.isConnected)return false
        return request('Save',{replyRules:true,expectedRevision:revision,settings:{...s,replies}})
      }
    })
    return panel
  }
  function richEditor(form,initial,manual=false,route){
    return window.eccEmbedEditor(form,{initial,manual,response:form.elements.response,botName:snap.botName,
      patch:'/branding/patch.png',prefix:base().commandPrefix,
      channel:()=>route?channelName(route):form.elements.channelId.selectedOptions[0]?.textContent||'All reply channels'})
  }
  function composeEmbed(text){
    if(!snap?.connected||busy||!channelId())return
    if(lanAdapter||window.eccLan)return window.eccLan.composeDiscordEmbed(text,channelId())
    const target=channelId(),draft=text.value,revision=snap.settingsRevision
    const route=routes(base()).find(r=>r.id===target)
    if(!route)return
    const d=node(document.body,'dialog','edc-dialog edc-large')
    d.onclose=()=>d.remove()
    node(d,'h2','','Send an embed')
    const form=node(d,'form')
    const response=field(form,'Message · optional','response','textarea',draft)
    response.maxLength=2000
    const rich=richEditor(form,null,true,route)
    const out=node(form,'output')
    const line=node(form,'div','edc-line')
    node(line,'i')
    btn(line,'Cancel',()=>d.close())
    const send=btn(line,'Send embed',null,'primary','send')
    send.type='submit'
    form.onsubmit=async e=>{
      e.preventDefault()
      if(busy||send.disabled)return
      if(revision!==snap.settingsRevision){
        out.textContent='Discord settings changed. Keep a copy of your draft and reopen the editor to confirm the bot and channel.'
        diagnostics('CONTEXT','Held an embed because the saved Discord settings changed.')
        return
      }
      if(!snap.connected||target!==channelId()||!routes(base()).some(row=>row.id===target)){out.textContent='Check the connected channel and reopen the editor.';return}
      out.textContent=rich.validate()
      if(out.textContent)return
      send.disabled=form.inert=true
      d.oncancel=event=>event.preventDefault()
      if(await request('Send',{channelId:target,expectedRevision:revision,text:response.value.trim(),embed:rich.read(),...rich.attachments()},out)){
        if(target===channelId()&&text.value===draft){
          text.value=''
          text.dispatchEvent(new Event('input',{bubbles:true}))
        }
        d.close()
      }else{
        send.disabled=form.inert=false
        d.oncancel=null
        out.textContent+=' Check Discord and channel permissions before retrying.'
      }
    }
    d.showModal()
  }
  function editor(rule,remove=false){
    const d=node(root,'dialog','edc-dialog')
    d.onclose=()=>d.remove()
    node(d,'h2','',remove?'Remove reply?':rule?'Edit reply':'Add reply')
    const form=node(d,'form')
    const old=base()
    let fields,rich
    const revision=snap.settingsRevision
    if(old.commandsEnabled)tip(form,'Editing replies keeps current command permissions unchanged.')
    if(remove)tip(form,'Remove the reply for “'+rule.trigger+'”? This cannot be undone.')
    else{
      d.classList.add('edc-large')
      const grid=node(form,'div','edc-grid')
      const trigger=field(grid,'Trigger','trigger','text',rule?.trigger||'')
      trigger.required=true;trigger.maxLength=120
      const category=field(grid,'Category · optional','category','text',rule?.category||'')
      category.maxLength=64
      field(grid,'Allowed role IDs · comma separated, blank for everyone','roleIds','text',(rule?.roleIds||[]).join(', '))
      const match=field(grid,'Match','match','select')
      match.add(new Option('Exact message','exact'))
      match.add(new Option('Contains text','contains'))
      match.value=rule?.match||'exact'
      const cooldown=field(grid,'Cooldown · seconds','cooldown','number',rule?.cooldown??30)
      cooldown.required=true;cooldown.min=1;cooldown.max=86400;cooldown.step=1
      const enabled=field(grid,'Enable automated reply','enabled','checkbox',rule?.enabled??true)
      const scope=field(grid,'Trigger channel','channelId','select')
      scope.add(new Option('All reply channels',''))
      for(const r of routes(old))scope.add(new Option(channelName(r)+(r.replies?'':' · replies off'),r.id))
      scope.value=rule?.channelId||''
      const ai=field(grid,'Generate with local AI','ai','checkbox',rule?.ai)
      const help=tip(form,'')
      ai.onchange=()=>{help.textContent=ai.checked?(old.aiModel?'Model · '+old.aiModel+' · Only the trigger message, AI instructions and expanded fallback are sent.':'Choose a local model in Bot Settings first.'):'Exact and contains rules run only in channels with Replies enabled.'}
      ai.onchange()
      const response=field(form,'Message · required fallback for AI','response','textarea',rule?.response||'')
      response.maxLength=1800
      const vars=node(form,'div','edc-vars')
      const values={user:'Player',channel:old.channelId,prefix:old.commandPrefix,server:'Server ID',bot:'ECC'}
      let target=response
      form.addEventListener('focusin',function onfocusin(e){if(['response','embedTitle','embedDescription','embedFooter','fieldName','fieldValue'].includes(e.target.name))target=e.target})
      for(const name in values)btn(vars,'{'+name+'}',()=>{
        if(!target.isConnected||target.disabled||target.closest('[hidden]'))target=response
        const token='{'+name+'}'
        if(target.value.length-(target.selectionEnd-target.selectionStart)+token.length>target.maxLength)return
        target.setRangeText(token,target.selectionStart,target.selectionEnd,'end')
        target.focus();rich.preview()
      })
      rich=richEditor(form,rule?.embed)
      fields=()=>({id:rule?.id||crypto.randomUUID(),enabled:enabled.checked,trigger:trigger.value.trim(),match:match.value,response:response.value.trim(),cooldown:cooldown.valueAsNumber,ai:ai.checked,channelId:scope.value,category:category.value.trim(),roleIds:rich.roleIds(),embed:rich.read()})
    }
    const error=node(form,'output')
    const line=node(form,'div','edc-line')
    node(line,'i')
    btn(line,'Cancel',()=>d.close())
    const submit=saveButton(line,remove?'Remove reply':'Save reply',null)
    submit.dataset.write='replies'
    submit.type='submit'
    form.onsubmit=async e=>{
      e.preventDefault()
      if(busy||!ready)return
      if(revision?revision!==snap.settingsRevision:JSON.stringify(base())!==JSON.stringify(old)){error.textContent='Settings changed. Reopen this reply to edit.';return}
      let replies=old.replies.filter(r=>r.id!==rule?.id)
      if(!remove){
        const r=fields()
        error.textContent=rich.validate()
        if(error.textContent)return
        if(r.ai&&!old.aiModel){error.textContent='Choose a local model in Bot Settings first.';return}
        if(!r.trigger||(!r.response&&(r.ai||!r.embed))||r.response.length>1800){error.textContent='Enter a trigger and a message of up to 1,800 characters. AI replies need fallback text.';return}
        if(r.trigger.startsWith(old.commandPrefix)){error.textContent='The command prefix is reserved.';return}
        replies=rule?old.replies.map(v=>v.id===r.id?r:v):[...replies,r]
      }
      form.inert=true
      d.oncancel=event=>event.preventDefault()
      if(await request('Save',{replyRules:true,expectedRevision:revision,settings:{...old,replies}},error))d.close()
      else{
        form.inert=false
        d.oncancel=null
      }
    }
    d.showModal()
  }
  function mount(container,list){
    root=container;profiles=list
    if(!root.classList.contains('ecc-discord')){
      root.classList.add('ecc-discord')
      bar=node(root,'div','edc-bar')
      glyph(node(bar,'h2','','Discord'),'Discord')
      tabs=node(bar,'div','edc-tabs')
      ;(lanAdapter?lanAdapter.tabs:names).forEach((name,i)=>btn(tabs,name,()=>select(i)))
      node(bar,'i')
      state=node(bar,'span','edc-state')
      connection=btn(bar,'Connect',()=>request(snap.connected?'Disconnect':'Connect'),'primary edc-connection')
      btn(bar,'Refresh',()=>request('Get'),'','refresh')
      view=node(root,'div','edc-view')
      feedback=node(root,'output','edc-foot')
    }
    activity()
    select(tab)
    if(!ready&&!busy)request('Get')
  }
  function mountLan(container,adapter){
    lanAdapter=adapter
    mount(container,[])
  }
  document.addEventListener('visibilitychange',()=>{if(visible()&&ready)render()})
  return {mount,mountLan,update,channelId,selectChannel,composeEmbed,renderMessage:message,
    hasDraft:()=>busy||!!lanPanel?.querySelector('.ee-form[data-edited]')||!!document.querySelector('dialog.edc-dialog[open] form.ee-form')}
})()

;globalThis.eccScriptTrace?.('finish','discord.js');
