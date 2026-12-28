'use strict'
;globalThis.eccScriptTrace?.('start','settings.js');
// Never navigate to a pasted origin. Convert its label into a private alias.
function eccLanNames(value){
  const names=[]
  for(const input of value.split(',').map(s=>s.trim()).filter(Boolean)){
    const raw=input.replace(/^https?:\/\//i,'').split(/[/?#]/)[0].replace(/:\d+$/,'').replace(/\.+$/,'')
    if(/[@:\\]/.test(raw))throw Error('Enter just a name without credentials, for example My Game Room.')
    const name=raw.toLowerCase().replace(/(?:\.home\.arpa|\.local|\.lan)$/,'')
      .normalize('NFKD').replace(/[\u0300-\u036f]/g,'').split('.').map(part=>part.replace(/[^a-z0-9-]+/g,'-').replace(/^-+|-+$/g,'')).filter(Boolean).join('.')
    if(!name||name.length>110||name.split('.').some(part=>part.length>63))throw Error('Use a shorter name with letters or numbers, for example Game Room.')
    names.push(name+'.home.arpa')
  }
  const unique=[...new Set(names)]
  if(unique.length>6)throw Error('Choose up to six different names.')
  return unique
}
// Keep drafts local to this editor. Temporary LAN access never enters the
// settings draft. Profile desktop preferences have their own save queue.
window.eccSettings=(()=>{
  const lan=window.eccLan
  const pages={
    general:['General & startup','settings'],
    appearance:['Appearance & desktop','Dashboard'],
    curseforge:['CurseForge','mods'],
    images:['Game images','wrench'],
    servers:['Server defaults','Profiles'],
    automation:['Automations','clock'],
    browser:['Browser access','net'],
    discord:['Discord integration','Discord'],
    agents:['AI agents','AI Agents'],
    performance:['Performance','Performance'],
    logging:['Logging & recording','file'],
    updates:['Updates & files','refresh'],
    about:['About ECC','user']
  }
  const {palettes,legacy}=lan?{palettes:lan.themeNames,legacy:[]}:window.eccThemeCatalog
  const startPages=['Dashboard','Performance','Profiles','Operations','Discord','AI Agents','Settings']
  const priorities=['Default','Normal','Idle','Below normal','Above normal','High']
  let root,body,status,current='general',saved,draft,defaults,revision,session=0,busy=false
  const log=(level,message,ms)=>window.eccDiagnostic?.(level,'Global Settings',message,ms)
  const dirty=()=>draft&&Object.keys(draft).some(key=>draft[key]!==saved[key])
  const node=(parent,tag,cls,text)=>{
    const n=document.createElement(tag)
    if(cls)n.className=cls
    if(text!=null)n.textContent=text
    parent.append(n)
    return n
  }
  const glyph=(n,id)=>n.insertAdjacentHTML('afterbegin',ico(id))
  function action(parent,text,icon,fn,cls=''){
    const b=node(parent,'button',cls,text)
    b.type='button'
    if(icon)glyph(b,icon)
    b.onclick=fn
    return b
  }
  function notice(message='',kind=''){
    status.textContent=message
    status.dataset.kind=kind
  }
  function refresh(){
    const changed=!!dirty()
    if(!lan&&nativeProfiles && root.dataset.pending!==String(changed||busy)){
      root.dataset.pending=String(changed||busy)
      window.chrome.webview.postMessage({type:'settings.draft',pending:changed||busy})
    }
    root.querySelector('.gs-state').textContent=busy?'Saving…':changed?'Unsaved changes':lan?'My account':nativeProfiles?'Desktop':'Browser preview'
    root.querySelector('.gs-state').classList.toggle('pending',changed)
    for(const b of root.querySelectorAll('.gs-save,.gs-discard'))b.disabled=!changed||busy
    root.querySelector('.gs-reset').disabled=busy
    root.querySelector('.gs-work').inert=busy
  }
  function question(title,message,choices){
    const d=node(document.body,'dialog','gs-dialog')
    glyph(node(d,'h2','',title),'settings')
    node(d,'p','',message)
    const buttons=node(d,'div','gs-actions')
    return new Promise(resolve=>{
      function finish(value){
        if(d.open)d.close(value)
        d.remove()
        resolve(value)
      }
      for(const [value,label] of choices)action(buttons,label,null,()=>finish(value),value==='ok'?'primary':'')
      d.oncancel=event=>{event.preventDefault();finish('cancel')}
      d.showModal()
    })
  }
  function validate(){
    if(lan)return palettes.includes(draft.Theme)&&typeof draft.Compact==='boolean'
    const ranges=[
      ['PollIntervalSeconds','performance',1,2147483647,'Enter a polling interval from 1 to 2147483647 seconds.'],
      ['AutoSaveIntervalMinutes','automation',1,2147483647,'Enter an auto-save interval from 1 to 2147483647 minutes.'],
      ['ScheduledRestartHours','automation',0,35791394,'Choose at least one second (0.000278 hours) and at most 35,791,394 hours, or zero when disabled.']
    ]
    for(const [key,page,min,max,reason] of ranges){
      const v=draft[key]
      if(!Number.isFinite(v)||v<min||v>max||
        (key==='ScheduledRestartHours'?(draft.ScheduledRestartEnabled&&v===0)||(v>0&&v<1/3600):!Number.isInteger(v))){
        render(page)
        notice(reason,'error')
        body.querySelector('[name="'+key+'"]')?.focus()
        return false
      }
    }
    return true
  }
  async function save(){
    if(busy||!dirty()||!validate())return false
    if(draft.DebugMode!==saved.DebugMode){
      const stamp=window.eccDraftGeneration(),revisionAtReview=revision
      const running=profiles.filter(p=>p.online).map(p=>p.profile+' ['+p.prefix+']')
      const result=await window.eccPatch.ask({title:'Change debug logging?',tone:'warning',
        message:'Logging changes apply immediately. ECC and the game servers will not restart.'+
          (running.length?'\n\nServers staying online\n'+running.join('\n'):'\nNo servers currently reported online.')+
          (draft.DebugMode?'\n\nDetailed logs may increase CPU and disk use.':''),
        choices:[{value:'cancel',label:'Cancel'},{value:'save',label:'Save changes'}]})
      if(result!=='save'||busy||revision!==revisionAtReview||window.eccDraftGeneration()!==stamp){
        log('CONTEXT','Debug preference review ended without saving. Existing servers were left running.')
        return false
      }
    }
    const start=performance.now(),token=session
    busy=true
    refresh()
    notice('Saving preferences…')
    log('DEBUG','Sending the current draft and its saved revision for validation.')
    try{
      const result=lan?await lan.preferences(draft,saved):await window.settingsRequest('Save',{values:Object.fromEntries(Object.entries(draft).filter(([key,value])=>saved[key]!==value)),revision})
      if(token!==session)return false
      accept(result)
      render(current)
      notice(lan?'Saved to your browser account.':nativeProfiles?'Settings saved.':'Saved in the browser preview.','ok')
      log('CONTEXT','Settings saved and read back.')
      return true
    }catch(e){
      if(token===session)notice((e?.message||'Unable to save settings.')+' Your edits are still here.','error')
      log('CONTEXT','Settings save failed. The draft was kept for review.');if(!e?.reported)log('ERROR','ECC could not confirm the settings save. The draft was kept for review. Check the validation message and saved revision before retrying.')
      return false
    }finally{
      if(token===session){busy=false;refresh()}
      log('PERF','Save and refresh completed',performance.now()-start)
    }
  }
  let installedVersion
  function accept(result){
    if(!result?.values||!result.defaults||result.revision==null)throw Error('ECC could not verify the saved preferences.')
    installedVersion=result.installedVersion
    saved={...result.values}
    draft={...saved}
    defaults=result.defaults
    revision=result.revision
  }
  function discard(){
    draft={...saved}
    window.eccPreviewTheme(draft.Theme)
    render(current)
    refresh()
    notice('Draft discarded.')
    log('CONTEXT','Restored the last saved preferences.')
  }
  async function reset(){
    if(await question(lan?'Restore my appearance defaults?':'Restore global defaults?','This replaces the current draft with ECC defaults. Review the changes and save to apply them. Server profiles, desktop layouts and credentials stay intact.',[['cancel','Cancel'],['ok','Restore defaults']])!=='ok')return
    draft={...draft,...defaults}
    window.eccPreviewTheme(draft.Theme)
    render(current)
    refresh()
    notice(dirty()?'Defaults loaded for review.':'Already using defaults.')
    log('CONTEXT','Loaded global defaults into the draft for review.')
  }
  async function leave(fn){
    if(busy)return
    if(dirty()){
      const answer=await question('Keep your changes?',lan?'You have unsaved account preferences. Local drafts stay in this tab.':'You have unsaved global settings. Desktop layouts are saved separately.',[['cancel','Cancel'],['discard','Discard'],['ok','Save']])
      if(answer==='discard')discard()
      else if(answer!=='ok'||!await save())return
    }
    fn()
  }
  // Route only navigation through the guard. Live Logs remains usable.
  document.addEventListener('click',event=>{
    if(!root||root.hidden||!event.target.closest)return
    const target=event.target.closest('nav button,#personalize .personal-head button,#personalize .personal-grid article:first-child button:first-of-type')
    if(!target)return
    if(target===settingsNav||dirty()||busy){
      event.preventDefault()
      event.stopImmediatePropagation()
      if(target!==settingsNav&&!busy){
        // A save can rebuild the personalization panel. Resolve its controls again.
        const selector=target.closest('#personalize')?(target.closest('.personal-head')?'.personal-head button':'.personal-grid article:first-child button:first-of-type'):null
        const selected=selector?body.querySelector('#personalize .personal-head select')?.value:null
        leave(()=>{
          if(!selector)return target.click()
          const picker=body.querySelector('#personalize .personal-head select')
          if(picker&&selected){picker.value=selected;picker.dispatchEvent(new Event('change'))}
          body.querySelector('#personalize '+selector)?.click()
        })
      }
    }
  },true)
  function card(title,icon,description){
    const section=node(body,'article','gs-card')
    glyph(node(section,'h3','',title),icon)
    if(description)node(section,'p','gs-hint',description)
    return section
  }
  const badge=document.getElementById('updateBadge')
  badge.onclick=()=>mount(settingsPage,'updates')
  function confirmHost(panel,message){
    return new Promise(resolve=>{
      const dialog=node(panel,'dialog','gs-dialog')
      node(dialog,'p','gs-hint',message)
      const password=input(dialog,'Owner password','password')
      password.autocomplete='off'
      password.required=true
      const actions=node(dialog,'div','gs-actions')
      action(actions,'Cancel',null,()=>dialog.close())
      action(actions,'Confirm',null,()=>{if(password.reportValidity())dialog.close('confirm')},'primary')
      dialog.onclose=()=>{
        resolve(dialog.returnValue==='confirm'?password.value:null)
        password.value=''
        dialog.remove()
      }
      dialog.showModal()
      password.focus()
    })
  }
  function releaseCheck(){
    const lan=window.eccLan
    const installed=installedVersion?'Installed version '+installedVersion+' · ':''
    const panel=card('ECC updates','refresh',installed+'Preferences apply immediately. Verified packages stay in Requirements/Updates. Installing or rolling back requires confirmation and restarts ECC.')
    if(lan)panel.querySelector('p').textContent=installed+'Installation restarts ECC and disconnects browsers. Offline packages and rollback require the server PC.'
    if(!lan&&(!nativeProfiles||!window.diagnosticsRequest)){
      node(panel,'p','gs-hint','Open the desktop app to check for ECC releases.')
      return
    }
    panel.classList.add('gs-release')
    const detail=node(panel,'p','gs-hint')
    const prefs=node(panel,'div','gs-actions')
    const channel=node(prefs,'select')
    channel.setAttribute('aria-label','Release channel')
    for(const name of ['Stable','Beta'])node(channel,'option','',name)
    function toggle(title){
      const label=node(prefs,'label','gs-value')
      const input=node(label,'input')
      input.type='checkbox'
      input.setAttribute('role','switch')
      label.append(title)
      return input
    }
    const automatic=toggle('Check automatically')
    const download=toggle('Download when available')
    const tools=node(panel,'div','gs-actions')
    const check=action(tools,'Check now','refresh',()=>request('CheckRelease'))
    const fetchPackage=action(tools,'Download','',()=>request('DownloadRelease'))
    const later=action(tools,'Later','',()=>request('LaterRelease'))
    const cancel=action(tools,'Cancel','',()=>request('CancelUpdate'))
    const offline=action(tools,'Verify offline package','',()=>request('VerifyOffline'))
    const install=action(tools,'Install download','',()=>review('download',install))
    const local=action(tools,'Install offline','',()=>review('offline',local))
    const rollback=action(tools,'Roll back','',()=>review('rollback',rollback))
    if(lan)for(const item of [offline,local,rollback])item.remove()
    const status=node(panel,'output','gs-status')
    status.setAttribute('role','status')
    const progress=node(panel,'progress')
    progress.setAttribute('aria-label','ECC update download')
    progress.max=100
    progress.hidden=true
    const verification=node(panel,'output','gs-status')
    verification.setAttribute('role','status')
    const release=node(panel,'details')
    node(release,'summary','','Release notes & changelog')
    const notes=node(release,'p','gs-hint')
    const past=node(panel,'details')
    node(past,'summary','','Update history')
    const history=node(past,'p','gs-hint')
    const date=value=>value?new Date(value).toLocaleString():'Never'
    const controls=[channel,automatic,download,check,fetchPackage,later,offline,install,local,rollback]
    function lock(disabled){
      for(const control of controls)control.disabled=disabled
    }
    let timer,sequence=0
    function offer(button,label,version){
      button.hidden=!version
      button.dataset.version=version||''
      if(version)updateDisplayText(button,label+' · '+version)
    }
    async function review(source,button){
      const version=button.dataset.version
      if(button.disabled||button.hidden||!version)return
      lock(true)
      clearTimeout(timer)
      ++sequence
      const rollback=source==='rollback'
      const op=rollback?'RollbackUpdate':'InstallUpdate'
      const trace=(level,text,ms)=>window.eccDiagnostic?.(level,'ECC updates',op+' · '+source+' · '+text,ms)
      const reviewStart=performance.now()
      if(lan){
        try{
          trace('DEBUG','Checking browser approval.')
          const password=await confirmHost(panel,'Install ECC '+version+' and restart the host? All browsers will disconnect. Reconnection requires browser access to start automatically.')
          if(!password){
            trace('CONTEXT','Cancelled before submitting.')
            return
          }
          trace('CONTEXT','Requested installation from the host.')
          status.textContent='Requesting installation…'
          const result=await lan.host('InstallUpdate',{version,password})
          status.textContent=result.message
        }catch(error){
          trace('ERROR','Browser installation was not confirmed. Check host status and update history.')
          status.textContent=error.message
        }finally{
          trace('PERF','Browser review including approval.',performance.now()-reviewStart)
          timer=setTimeout(()=>request('UpdateStatus'),5000)
        }
        return
      }
      const output=(text,error=false)=>{
        verification.dataset.kind=error?'error':''
        verification.textContent=text
      }
      let start
      try{
        trace('DEBUG','Checking desktop readiness.')
        const reason=window.eccUpdateBlocker()
        if(reason)throw Error(reason)
        const choice=await window.eccPatch.ask({
          title:button.textContent,
          message:'Keep servers stopped and browser access off. ECC will check the files and ask for final approval. Only after you confirm will ECC automatically stop any active REC recording, replace its application files and restart.',
          choices:[{label:'Cancel',value:'cancel'},{label:'Review and verify',value:'yes'}]
        })
        if(choice!=='yes'||!panel.isConnected||root.hidden||current!=='updates'){
          trace('CONTEXT','Cancelled before submitting.')
          return
        }
        const blocked=window.eccUpdateBlocker()
        if(blocked)throw Error(blocked)
        trace('CONTEXT','Requested verification for '+version)
        output('Checking files and server status…')
        start=performance.now()
        const result=await window.diagnosticsRequest(op,{source,version})
        output(result.message)
      }catch(e){
        // The host already logged the specific safety decision. Avoid turning
        // an intentional pause or cancelled prompt into a second error.
        if(e?.reported)trace('CONTEXT','The host postponed this request. Review the reason in Updates & files.')
        else if(start===undefined)trace('CONTEXT','Desktop review stopped before contacting the installer. Check the displayed requirements.')
        else trace('ERROR','No confirmed installer response. Check the installed version and update history before trying again.')
        output(e.message||'Update failed. Review update history.',true)
      }finally{
        if(start!==undefined)trace('PERF','Host request duration.',performance.now()-start)
        else trace('PERF','Desktop review before submission.',performance.now()-reviewStart)
        if(panel.isConnected&&current==='updates')request('UpdateStatus')
      }
    }
    async function request(op){
      if(!panel.isConnected)return
      clearTimeout(timer)
      const id=++sequence
      const input={channel:channel.value,automatic:automatic.checked,download:download.checked}
      let delay=5000
      if(op!=='UpdateStatus'){
        lock(true)
        cancel.disabled=true
      }
      try{
        if(op==='VerifyOffline'){
          verification.dataset.kind=''
          verification.textContent='Choose a package for verification…'
          const result=await window.diagnosticsRequest(op)
          verification.textContent=result.message
          return
        }
        let args
        if(lan&&op==='SaveUpdatePreferences'){
          const password=await confirmHost(panel,'Save '+input.channel+' update preferences for the ECC host?')
          if(!panel.isConnected)return
          if(password)args={...input,password}
          else op='UpdateStatus'
        }
        const r=lan?await lan.host(op,args):await window.diagnosticsRequest(op,input)
        if(id!==sequence||!panel.isConnected)return
        if(r.badge)updateDisplayText(badge,r.badge)
        channel.value=r.channel
        automatic.checked=r.automatic
        download.checked=r.download
        lock(!r.ready||r.busy)
        cancel.hidden=cancel.disabled=!r.busy
        fetchPackage.hidden=!r.canDownload
        later.hidden=!r.canDownload
        const transactions=r.transactions||[]
        offer(install,'Install download',r.staged&&r.version)
        offer(local,'Install offline',r.offlineVersion)
        offer(rollback,'Roll back',r.rollbackAvailable&&r.rollbackVersion)
        updateDisplayText(detail,'Last successful check · '+date(r.lastSuccess))
        status.dataset.kind=r.error?'error':''
        updateDisplayText(status,(r.version?'v'+r.version+' · ':'')+r.message)
        progress.hidden=!r.busy||!/^Downloading ECC update\b/.test(r.message)
        const percent=/^Downloading ECC update \((\d{1,3})%/.exec(r.message)
        if(percent)progress.value=Number(percent[1])
        else progress.removeAttribute('value')
        updateDisplayText(notes,r.notes||'No release notes available.')
        updateDisplayText(history,transactions.map(t=>[date(t.timestamp),t.actor,t.version,t.outcome,t.message,t.elapsedMs+' ms'].join(' · ')).concat((r.history||[]).map(entry=>
          date(entry.timestamp)+' · '+entry.channel+(entry.version?' v'+entry.version:'')+
          ' · '+(entry.error?'Error · ':'')+entry.message
        )).join('\n')||'No update history yet.')
        if(r.busy||!r.ready)delay=500
      }catch(error){
        if(id!==sequence||!panel.isConnected)return
        delay=1000
        progress.hidden=true
        const output=op==='VerifyOffline'?verification:status
        output.dataset.kind='error'
        output.textContent=error.message||'Update request failed.'
      }finally{
        if(id===sequence&&panel.isConnected&&current==='updates')
          timer=setTimeout(()=>{if(!root.hidden&&current==='updates')request('UpdateStatus')},op==='VerifyOffline'?0:delay)
      }
    }
    automatic.onchange=download.onchange=channel.onchange=()=>request('SaveUpdatePreferences')
    lock(true)
    install.hidden=local.hidden=rollback.hidden=true
    fetchPackage.hidden=later.hidden=cancel.hidden=true
    queueMicrotask(()=>request('UpdateStatus'))
  }
  function input(parent,label,type='text',value=''){
    const wrap=node(parent,'label','gs-access-field',label)
    const control=node(wrap,type==='select'?'select':'input')
    if(type!=='select')control.type=type
    if(type==='checkbox'){wrap.classList.add('gs-check');control.checked=!!value}
    else control.value=value
    return control
  }
  // Both clients preview the next listener. Never send draft names to DNS
  // or put a pasted URL, address or certificate into diagnostic messages.
  function addressPreview(parent,picker,port,aliases){
    const preview=node(parent,'span','gs-lan-wide gs-url')
    const hint=node(parent,'span','gs-lan-wide gs-hint')
    preview.setAttribute('aria-live','polite')
    let ready=[]
    function update(){
      ready=[]
      aliases.setCustomValidity('')
      try{ready=eccLanNames(aliases.value)}catch(error){aliases.setCustomValidity(error.message)}
      const valid=picker.value&&port.validity.valid
      preview.textContent=valid?[...ready,picker.value].map(s=>'https://'+s+':'+port.value+'/').join(' · '):''
      hint.textContent=aliases.validationMessage||(!valid?'Select a server address and an HTTPS port from 1024 to 65535.':
        'ECC uses the selected HTTPS port even when you paste a different port. '+(ready.length?
        'ECC adds .home.arpa. In local DNS on your router, point '+ready.join(', ')+' to '+picker.value+'. From another device on this LAN, open the name above. If the name is unknown (NXDOMAIN), use the numeric link, check that mapping and retry.':
        'Try My Game Room → my-game-room.home.arpa. Leave blank to connect by IP without setting up a name.'))
    }
    for(const control of [picker,port,aliases])control.oninput=update
    update()
    return function names(){return ready}
  }
  function ownerAccess(panel){
    const status=node(panel,'output','gs-status')
    const fields=node(panel,'div','gs-lan')
    async function request(op,args={}){
      for(const control of fields.querySelectorAll('button,input,select'))control.disabled=true
      try{
        if(op!=='AccessStatus'){
          const password=await confirmHost(panel,op==='StopAccess'?
            'Stop browser access and disable automatic startup? Everyone will disconnect. Restart access on the server PC.':
            'Save these settings for the next start? Changing the address or disabling automatic startup may require access to the server PC.')
          if(!password)return
          args.password=password
        }
        status.textContent=op==='StopAccess'?'Stopping browser access…':'Contacting ECC…'
        const r=await lan.host(op,args)
        fields.replaceChildren()
        status.textContent=[r.message,r.url].filter(Boolean).join(' · ')
        if(op==='StopAccess')return
        const ip=input(fields,'Server LAN address','select')
        for(const address of r.addresses)ip.add(new Option(address,address))
        ip.value=r.ip
        ip.required=true
        const port=input(fields,'HTTPS port','number',r.port)
        Object.assign(port,{min:1024,max:65535,required:true})
        const aliases=input(fields,'Browser names (comma separated)','text',r.aliases.join(', '))
        const auto=input(fields,'Start automatically when ECC opens','checkbox',r.autoStart)
        if(r.fingerprint)node(fields,'span','gs-lan-wide gs-address','Current certificate SHA-256 · '+r.fingerprint)
        node(fields,'p','gs-lan-wide gs-hint','Addresses below apply on the next start. Check the new certificate fingerprint on the server PC before trusting it. Stop disconnects everyone immediately.')
        const names=addressPreview(fields,ip,port,aliases)
        action(fields,'Save browser access',null,()=>{
          if(!ip.reportValidity()||!port.reportValidity()||!aliases.reportValidity())return
          request('SaveAccess',{ip:ip.value,port:port.valueAsNumber,aliases:names(),autoStart:auto.checked})
        },'primary')
        action(fields,'Stop browser access','stop',()=>request('StopAccess'))
      }catch(error){
        status.textContent=error.message
        if(!fields.childElementCount)action(fields,'Retry','refresh',()=>request('AccessStatus'))
      }finally{
        for(const control of fields.querySelectorAll('button,input,select'))control.disabled=false
      }
    }
    request('AccessStatus')
  }
  function browserAccess(){
    const panel=card('Browser access','net','Start HTTPS on a trusted private network. Stop disconnects browsers and turns off automatic startup. Revoke devices separately to forget saved sign-ins.')
    if(!nativeProfiles||typeof window.eccLanRequest!=='function'){
      node(panel,'p','gs-hint','Open ECC Desktop on the server PC to configure access and manage users.')
      return
    }
    const state=node(panel,'output','gs-status')
    state.setAttribute('role','status')
    const tools=node(panel,'div','gs-lan')
    const accounts=card('Users & permissions','user','Changes apply immediately. Keep at least one active owner. Editing access or resetting a password signs the affected users out.')
    const list=node(accounts,'div','gs-lan')
    const help=card('Connect from another PC','Dashboard')
    const steps=node(help,'ol','gs-steps')
    node(steps,'li','','Reserve the server IP on your router. For each optional name, point a local DNS record to that IP. Check the name on another PC and keep the numeric HTTPS address for recovery.')
    node(steps,'li','','Open the exact HTTPS address shown here. Compare the certificate SHA-256 fingerprint with this PC before trusting a self-signed certificate. If it differs, close the page. Check again after changing addresses or names.')
    node(steps,'li','','Sign in separately on each new hostname. Remember only personal devices. Sign out on shared PCs.')
    node(help,'p','gs-hint','If needed, allow the selected TCP port for ECC on the Windows Private network profile, scoped to the local subnet. Do not forward the port on your router.')
    function connection(result){
      if(result.running){
        action(tools,'Stop browser access','stop',()=>change('Stop'))
        const active=new URL(result.url)
        action(tools,'Check address',null,()=>change('CheckAddress',active.hostname,{port:Number(active.port),aliases:result.aliases||[]}))
        for(const url of new Set([result.url,...(result.urls||[])].filter(Boolean))){
          const line=node(tools,'div','gs-access-row gs-lan-wide')
          node(line,'strong','gs-url',url)
          const copy=action(line,'Copy URL',null,async()=>{
            try{await navigator.clipboard.writeText(url);copy.textContent='Copied'}
            catch{copy.textContent='Select and copy manually'}
          })
        }
        node(tools,'span','gs-lan-wide gs-address','Certificate SHA-256 · '+result.fingerprint)
        if(result.pendingUrls?.length)node(tools,'p','gs-lan-wide gs-hint','Saved for the next start only · '+result.pendingUrls.join(' · '))
      }else if(result.hasOwner&&result.addresses.length){
        const picker=input(tools,'Server LAN address','select')
        for(const address of result.addresses)picker.add(new Option(address,address))
        const port=input(tools,'HTTPS port','number',result.port||58443)
        Object.assign(port,{min:1024,max:65535,required:true})
        const aliases=input(tools,'Browser name (optional, up to six separated by commas)','text',(result.aliases||[]).join(', '))
        aliases.placeholder='My Game Room'
        const auto=input(tools,'Start automatically when ECC opens','checkbox',result.autoStart)
        const names=addressPreview(tools,picker,port,aliases)
        action(tools,'Check address',null,()=>{
          if(port.reportValidity()&&aliases.reportValidity())change('CheckAddress',picker.value,{port:port.valueAsNumber,aliases:names()})
        })
        action(tools,'Start browser access','play',()=>{
          if(port.reportValidity()&&aliases.reportValidity())change('Start',picker.value,{port:port.valueAsNumber,aliases:names(),autoStart:auto.checked})
        },'primary')
      }
      if(!result.running&&result.autoStart)action(tools,'Disable automatic startup',null,()=>change('Stop'))
      action(tools,'Refresh','refresh',()=>change('List'))
    }
    function withProfiles(view){
      return {...view,profiles:profiles.map(({prefix,profile})=>({prefix,profile}))}
    }
    function showConnection(result){
      tools.replaceChildren()
      connection(result)
      state.textContent=result.running?'Online · '+(result.autoStart?'Automatic startup':'Manual startup'):!result.hasOwner?'Off · Create the first owner on this PC.':result.addresses.length?'Off · Select a private LAN address.':'Off · No private IPv4 address found. Connect to a trusted LAN and refresh.'
      state.dataset.kind=result.running?'ok':''
    }
    async function change(op,ip='',extra={}){
      if(tools.inert||!panel.isConnected)return
      const started=performance.now()
      tools.inert=list.inert=true
      state.dataset.kind=''
      state.textContent='Checking browser access…'
      try{
        log('DEBUG','Checking browser access · '+op)
        const result=await window.eccLanRequest(op,ip,extra)
        log('CONTEXT','Browser access completed · '+op)
        if(!panel.isConnected)return
        if(op==='CheckAddress'){
          state.textContent=result.message
          return
        }
        showConnection(result)
        window.eccLanUsers(list,async(op,ip,data)=>{
          const result=await window.eccLanRequest(op,ip,data)
          if(panel.isConnected&&!data.preview)showConnection(result)
          return withProfiles(result)
        },withProfiles(result))
      }catch(error){
        log('ERROR','Browser access operation '+op+' failed.')
        if(!panel.isConnected)return
        state.dataset.kind='error'
        state.textContent=error?.message||'Could not confirm browser access. Refresh to check its state.'
        if(!tools.childElementCount)action(tools,'Refresh','refresh',()=>change('List'))
        state.scrollIntoView({block:'nearest'})
      }finally{
        tools.inert=list.inert=false
        log('PERF','Browser access operation '+op,performance.now()-started)
      }
    }
    change('List')
  }
  function field(section,key,label,description,opts={}){
    if(!Object.hasOwn(draft,key))return
    const row=node(section,'label','gs-row')
    const lines=node(row,'span','gs-lines')
    node(lines,'span','',label)
    if(description)node(lines,'small','',description)
    const cell=node(row,'span','gs-value')
    const input=node(cell,opts.options?'select':'input')
    input.name=key
    input.setAttribute('aria-label',label)
    if(opts.options){
      for(const option of opts.options)input.add(new Option(option,option))
      if(key==='Theme'&&!lan){
        const group=node(input,'optgroup')
        group.label='Legacy palettes'
        for(const name of legacy)group.append(new Option(name,name))
      }
      input.value=draft[key]
    }else if(opts.unit){
      input.type='number'
      input.min=opts.min
      input.max=opts.max
      input.step=opts.step||1
      input.value=draft[key]??''
      node(cell,'small','',opts.unit)
    }else{
      input.type='checkbox'
      input.setAttribute('role','switch')
      input.checked=draft[key]===true
    }
    input.oninput=()=>{
      draft[key]=input.type==='checkbox'?input.checked:input.type==='number'?(Number.isFinite(input.valueAsNumber)?input.valueAsNumber:null):input.value
      if(key==='Theme')window.eccPreviewTheme(draft.Theme)
      if(key==='ScheduledRestartEnabled'&&input.checked&&draft.ScheduledRestartHours===0){
        draft.ScheduledRestartHours=6
        body.querySelector('[name=ScheduledRestartHours]').value=6
      }
      notice()
      refresh()
    }
  }
  function link(section,title,glyph,run){
    action(section,title,glyph,()=>leave(run),'gs-link')
  }
  function discordTab(name){
    showDiscord()
    Array.from(discordPage.querySelectorAll('.edc-tabs button')).find(b=>b.textContent===name)?.click()
  }
  let latestWriter,latestRecording,after=0,checking=false
  const recStatus=document.getElementById('recStatus')
  if(location.protocol==='http:'&&['127.0.0.1','localhost','[::1]'].includes(location.hostname)){
    document.getElementById('listenerStatus').textContent='Local · '+location.host
  }
  if(!nativeProfiles)recStatus.textContent='REC · Preview'
  const mib=n=>(Number(n||0)/1048576).toFixed(1)+' MiB'
  function recordingSummary(r){
    const when=t=>t?new Date(t).toLocaleString():'—'
    const duration=new Date(Math.max(0,r.elapsedSeconds||0)*1000).toISOString().slice(11,19)
    // History has no writer totals or drive snapshot. Keep current counters out of past sessions.
    const storage=n=>n==null?'unknown':n<1048576?n.toLocaleString()+' bytes':mib(n)
    const current=r.enabled===undefined?[]:[
      'Host session skipped events '+(latestWriter?.skipped??'unknown')+' / dropped records '+(r.dropped??'unknown'),
      'Budget remaining '+storage(r.budgetBytes==null||r.retainedBytes==null?null:Math.max(0,r.budgetBytes-r.retainedBytes)),
      'Last usable disk space after reserve '+storage(r.usableBytes)]
    return [[...new Set([r.state,r.outcome].filter(Boolean))].join(' / '),'Started '+when(r.startedUtc),Math.floor((r.elapsedSeconds||0)/86400)+'d '+duration,
      (r.eventCount||0)+' events',(r.written||0)+' samples',(r.bytesWritten||0).toLocaleString()+' bytes',
      'Last write '+when(r.lastWriteUtc),(r.categories||[]).join(' / '),...current,r.destination].filter(Boolean).join(' · ')
  }
  function paintHealth(){
    const w=latestWriter,r=latestRecording
    const problem=['Failed','Blocked','Retrying'].includes(r?.state)
    const alert=problem||r?.outcome==='Delayed'||r?.dropped>0||w?.skipped>0
    if(r){
      const label='REC · '+(r.enabled&&!problem?r.outcome||r.state:r.state)+(r.dropped>0?' · '+r.dropped+' dropped':'')
      if(recStatus.textContent!==label){
        recStatus.textContent=label
      }
      if(recStatus.dataset.active!==String(r.enabled))recStatus.dataset.active=String(r.enabled)
      recStatus.classList.toggle('diag-alert',alert)
    }
    const journal=document.getElementById('journal-health'),rec=document.getElementById('recording-health')
    if(journal&&w){
      journal.textContent=w.state+' · '+w.message+' Pending '+w.pending+' · Storage failures '+w.failures+' · Dropped '+w.dropped+' · Errors lost '+w.droppedErrors+' · REC events skipped '+(w.skipped||0)
      journal.classList.toggle('diag-alert',w.state==='Retrying'||w.droppedErrors>0)
    }
    if(rec&&r){
      rec.textContent=recordingSummary(r)+' · '+r.message+' · '+mib(r.retainedBytes)+' retained · Budget '+mib(r.budgetBytes)+' · Queued '+r.queued+' · Dropped '+r.dropped+' · Retries '+r.retries
      rec.classList.toggle('diag-alert',alert)
    }
  }
  // A request goes directly to the diagnostic snapshot, never into the game worker queue.
  function openJournal(request=''){
    if(lan&&!lan.readJournal)return
    const modal=node(document.body,'dialog','ecc-journal')
    modal.setAttribute('aria-labelledby','ecc-journal-title')
    const top=node(modal,'div','ej-tools')
    glyph(node(top,'h2','','Desktop Journal'),'file')
    top.querySelector('h2').id='ecc-journal-title'
    const reload=action(top,'Refresh','refresh',()=>read())
    action(top,'Close',null,()=>modal.close())
    const status=node(modal,'div','ej-status')
    status.setAttribute('role','status')
    const modes=node(modal,'div','ej-tools')
    const tabs=['Notifications','Activity','History'].map((title,i)=>action(modes,title,null,()=>{
      mode=i;page=0;render()
    }))
    node(modes,'small','','Current session')
    const controls=node(modal,'div','ej-tools')
    const search=node(controls,'input')
    search.type='search'
    search.value=request
    search.placeholder='Find a profile, action or message…'
    search.setAttribute('aria-label','Search Desktop Journal')
    const filter=node(controls,'select')
    filter.setAttribute('aria-label','Filter by journal level')
    for(const level of ['All levels','ERROR','WARN','CONTEXT','DEBUG','PERF'])node(filter,'option','',level)
    const state=node(controls,'select')
    state.setAttribute('aria-label','Incident status')
    for(const title of ['Open incidents','New','Acknowledged','Resolved','All incidents'])node(state,'option','',title)
    const rows=node(modal,'div','ej-list')
    rows.tabIndex=0
    rows.setAttribute('aria-label','Journal entries, newest first')
    const foot=node(modal,'div','ej-tools')
    const count=node(foot,'span')
    const prev=action(foot,'Newer',null,()=>{page--;render()})
    const next=action(foot,'Older',null,()=>{page++;render()})
    if(lan)tabs[0].hidden=tabs[2].hidden=true
    node(modal,'small','',lan?'Latest 384 activity entries · Full logs in Logs/Desktop on the host':'128 incident groups · Last 8 changes per group · 384 activity entries · Full logs in Logs/Desktop')
    let events=[],incidents=[],page=0,mode=lan||request?1:0
    function destination(r){
      const area=r.area.replace(/\[[^\]]+\]$/,'')
      const p=r.profile&&profiles.find(item=>item.prefix.toUpperCase()===r.profile.toUpperCase())
      if(/discord/i.test(area))return ['Discord',showDiscord]
      if(/performance|sensor|resource|disk|memory/i.test(area))return ['Performance',()=>showPerformance(p?.prefix)]
      if(/ECC Updates/i.test(area))return ['Updates',()=>mount(settingsPage,'updates')]
      if(/operations|schedule|backup/i.test(area))return ['Operations',showOperations]
      if(/AI metrics|AI agents/i.test(area))return ['AI Agents',showAgents]
      if(p){
        const apps=desktopTools(p)
        const name=/config/i.test(area)?'Config Editor':/game tools/i.test(area)?
          Object.keys(apps).find(n=>/mod|workshop/i.test(n)&&/mod|workshop/i.test(area))||
          Object.keys(apps).find(n=>/hytale manager/i.test(n))||'Server Manager':'Server Control'
        const login=area.startsWith('Server Control · Login ')&&p.id==='hy'&&p.online&&!serverLocked(p)
        return [login?'Server Login':name,()=>{
          if(!profiles.includes(p))return showProfiles()
          switchDesktop(p)
          bringTool(name)
          if(login)serverLogin(p)
        }]
      }
      if(/profile|config|server|game tools/i.test(area))return ['Profiles',showProfiles]
      if(/settings/i.test(area))return ['Settings',()=>mount(settingsPage)]
      return ['Activity',null]
    }
    function incidentRow(fragment,r){
      const row=node(fragment,'div','ej-row ej-incident')
      row.dataset.level=r.level
      const when=new Date(r.time)
      const time=node(row,'time','',when.toTimeString().slice(0,8))
      time.dataset.tip=when.toLocaleString()
      node(row,'b','',r.level==='CONTEXT'?'Done':r.level)
      const body=node(row,'div')
      node(body,'strong','',r.area+(r.count>1?' · ×'+r.count:''))
      node(body,'div','',r.detail)
      node(body,'small','',r.resolved?'Resolved':r.acknowledged?'Acknowledged':'New')
      if(mode===2){
        for(const h of r.history||[])node(body,'div','ej-transition',new Date(h.time).toLocaleString()+' · '+({acknowledge:'Acknowledged',resolve:'Resolved',reopen:'Reopened',cleared:'Cleared by worker'})[h.action])
      }
      const links=node(row,'div','ej-tools')
      const [title,go]=destination(r)
      action(links,title,null,()=>{
        if(!go){mode=1;page=0;filter.selectedIndex=0;search.value=r.area;render();return}
        modal.close()
        leave(go)
      })
      if(r.level!=='CONTEXT'){
        for(const op of r.resolved?['reopen']:r.acknowledged?['resolve']:['acknowledge','resolve'])
          action(links,{resolve:'Resolve',reopen:'Reopen',acknowledge:'Acknowledge'}[op],null,()=>read({id:r.id,action:op})).disabled=reload.disabled
      }
    }
    function render(){
      tabs.forEach((b,i)=>{b.setAttribute('aria-pressed',String(mode===i));b.classList.toggle('primary',mode===i)})
      filter.hidden=mode!==1;state.hidden=mode!==0
      rows.setAttribute('aria-label',tabs[mode].textContent)
      const q=search.value.trim().toLowerCase()
      const matches=(mode===1?events:incidents).filter(r=>
        // A search for request 11 must not match request 110.
        (!request||search.value!==request||mode!==1||
          (lan?r.detail.startsWith(request+' · '):r.area===request))&&
        (mode===1?(!filter.selectedIndex||filter.value===r.level):mode===2?(r.resolved||r.history?.length):
          [!r.resolved,!r.acknowledged&&!r.resolved,r.acknowledged&&!r.resolved,r.resolved,true][state.selectedIndex])&&
        (!q||(r.area+' '+r.detail+' '+(r.profile||'')).toLowerCase().includes(q)))
      page=Math.max(0,Math.min(page,Math.ceil(matches.length/40)-1))
      const start=page*40
      const batch=matches.slice(start,start+40)
      const fragment=document.createDocumentFragment()
      for(const r of batch){
        if(mode!==1){incidentRow(fragment,r);continue}
        const row=node(fragment,'div','ej-row')
        row.dataset.level=r.level
        const when=new Date(r.time)
        const time=node(row,'time','',when.toTimeString().slice(0,8))
        time.dataset.tip=when.toLocaleString()
        node(row,'b','',r.level)
        const body=node(row,'div')
        node(body,'strong','',r.area)
        node(body,'div','',r.detail+(Number.isFinite(r.ms)?' · '+r.ms+' ms':''))
      }
      if(!batch.length)node(fragment,'p','',request&&search.value===request&&mode===1?
        'This request is outside the available activity. Check Logs/Desktop on the host for the request number.':
        q?'No matches.':mode===0?'No incidents in this view.':mode===2?'No changes or completed operations yet.':'No recent events.')
      rows.replaceChildren(fragment)
      rows.scrollTop=0
      count.textContent=matches.length?(start+1)+'–'+(start+batch.length)+' of '+matches.length:'0 entries'
      prev.disabled=page===0
      next.disabled=start+batch.length>=matches.length
    }
    async function read(change){
      if(reload.disabled)return
      if(!lan&&!window.diagnosticsRequest){
        status.textContent='Open ECC Desktop to read the local journal. Browser previews have no journal access.'
        reload.disabled=true
        render()
        return
      }
      reload.disabled=true
      status.textContent='Reading session activity…'
      try{
        if(lan){
          const data=await lan.readJournal()
          if(!modal.open)return
          events=data.events.map(r=>({time:r.stamp,level:r.level,area:'Program',detail:r.text})).reverse()
          page=0
          status.textContent='Host activity · Updated '+new Date().toLocaleTimeString()
          return
        }
        const data=change?await window.diagnosticsRequest('Incident',change):await window.diagnosticsRequest('Journal')
        if(!modal.open)return
        events=data.events.slice().reverse()
        incidents=data.incidents||[]
        if(!data.incidents)mode=1
        status.textContent=data.writer.message+' · '+data.writer.pending+' pending · '+data.writer.dropped+' dropped'
        if(!change)page=0
      }catch{
        status.textContent='Could not refresh the journal. Previous results may be stale. Check Logs/Desktop on the ECC host.'
      }finally{reload.disabled=false;if(modal.open)render()}
    }
    search.oninput=filter.onchange=state.onchange=()=>{page=0;render()}
    modal.onclose=()=>modal.remove()
    modal.showModal()
    search.focus()
    read()
  }
  document.getElementById('openJournal').onclick=()=>openJournal()
  // Browser permissions arrive after script initialization and can change mid-session.
  // Check again on every open, even if the row was drawn before a revocation.
  window.eccOpenRequestJournal=openJournal
  async function health(){
    if(checking||!window.diagnosticsRequest)return
    checking=true
    try{
      const {writer,events,updateBadge,recording}=await window.diagnosticsRequest('Health',{after})
      if(updateBadge&&badge.textContent!==updateBadge)badge.textContent=updateBadge
      latestWriter=writer
      if(recording){
        latestRecording=recording
        window.eccOperations?.recording?.(recording,recordingSummary)
        recStatus.dataset.tip=recordingSummary(recording)
      }
      if(events.length){
        const rows=events.map(e=>{
          const when=new Date(e.time)
          const stamp=new Date(e.time-when.getTimezoneOffset()*60000).toISOString().slice(0,19).replace('T',' ')
          return {text:e.area+' · '+e.detail+(Number.isFinite(e.ms)?' · '+e.ms+' ms':''),
            level:e.level,diagnosticTime:stamp,botJournal:!recording?.enabled&&/^Discord(?: |$)/.test(e.area)}
        })
        const omitted=events[0].id-after-1
        if(omitted>0)rows.unshift({text:omitted+' diagnostic events aged out of Live Logs. Check Journal and recording counters.',level:'WARN'})
        appendServerLogs(rows)
        if(rows.some(row=>row.level==='ERROR'))window.eccFailureNotice?.()
        after=events.at(-1).id
      }
      paintHealth()
    }catch{latestWriter=null;const el=document.getElementById('journal-health');if(el)el.textContent='Journal health unavailable. Retrying…'}
    finally{checking=false}
  }
  if(!lan&&window.diagnosticsRequest){
    window.chrome.webview.addEventListener('message',({data})=>{
      if(data?.type!=='performance.sample')return
      latestRecording=data.recording
      paintHealth()
    })
    // Keep diagnostics available even when hardware sampling is unavailable.
    setTimeout(health,500)
    setInterval(health,3000)
  }
  function diagnostics(section){
    const controls=node(section,'div','diag-actions')
    const hint=node(section,'p','gs-hint','Stop recording and save settings before replay or export. Only reviewed history cleanup removes archived originals.')
    const replay=node(section,'div','')
    const cancel=action(section,'Cancel export',null,async()=>{
      cancel.disabled=true
      hint.textContent='Cancelling export…'
      try{await window.diagnosticsRequest('CancelJob',{job})}
      catch(e){hint.textContent=e.message;cancel.disabled=false}
    })
    cancel.hidden=true
    let job
    hint.setAttribute('role','status')
    async function run(op){
      for(const b of controls.children)b.disabled=true
      try{
        if(op==='Private'||op==='Sanitized'){
          const privateCopy=op==='Private'
          const choice=await window.eccPatch.ask({title:privateCopy?'Create a private archive?':'Create a sanitized summary?',
            message:privateCopy?'Private files may contain server details and sensitive text. Keep this ZIP on a trusted device.':'Save an aggregate report locally. Review it before sharing.',
            choices:[{label:'Cancel',value:'cancel'},{label:'Create',value:'yes',danger:privateCopy}]})
          if(choice!=='yes')return
        }
        hint.textContent='Working in the background…'
        if(op==='Private'||op==='Sanitized'){
          job=crypto.randomUUID()
          cancel.hidden=cancel.disabled=false
        }
        let result=await window.diagnosticsRequest(op,job?{job}:{},({done,total,bytes})=>{
          if(!cancel.disabled)hint.textContent=done+' of '+total+' segments processed · '+mib(bytes)+' read'+(done===total?' · Finishing…':'')
        })
        if(op==='Replay'){
          replay.replaceChildren()
          if(result.ok&&result.frames?.length){
            const frames=result.frames
            const title=node(replay,'p','gs-hint')
            const slider=node(replay,'input','')
            slider.type='range'
            slider.setAttribute('aria-label','Recorded sample')
            slider.min='0'
            slider.max=String(frames.length-1)
            slider.value=slider.max
            const view=node(replay,'pre','')
            view.style.cssText='max-height:16rem;overflow:auto;white-space:pre-wrap'
            const show=()=>{
              const i=Number(slider.value),frame=frames[i]
              title.textContent='REC replay · '+(i+1)+' / '+frames.length+' · '+new Date(frame.utc).toLocaleString()
              view.textContent=Object.entries(frame).filter(([k])=>k!=='utc').sort(([a],[b])=>a.localeCompare(b))
                .map(([k,v])=>k+'   '+(/\.(started|time)$/.test(k)&&v?new Date(v).toLocaleString():Number(v.toFixed(3)))).join('\n')
            }
            slider.oninput=show
            action(replay,'Close replay',null,()=>replay.replaceChildren())
            show()
          }
        }
        if(op==='HistoryPreview'&&result.ok&&result.files>0){
          const choice=await window.eccPatch.ask({title:'Archive and remove reviewed history?',
            message:result.files+' inactive files · '+mib(result.bytes)+'. ECC will verify a private ZIP in Exports before removing unchanged originals. Keep this archive private. Active files and reports stay in place.',
            items:result.items,choices:[{label:'Cancel',value:'cancel'},{label:'Archive & remove',value:'yes',danger:true}]})
          if(choice!=='yes'){hint.textContent='History unchanged.';return}
          result=await window.diagnosticsRequest('HistoryArchive',{ticket:result.ticket})
        }
        if(op==='Preview'&&result.ok&&result.files>0){
          const choice=await window.eccPatch.ask({title:'Clean up incomplete exports?',message:result.files+' abandoned staging files · '+mib(result.bytes)+'. Completed exports, logs and recordings will be retained.',
            choices:[{label:'Cancel',value:'cancel'},{label:'Remove files',value:'yes',danger:true}]})
          if(choice!=='yes'){hint.textContent='Cleanup cancelled.';return}
          result=await window.diagnosticsRequest('Cleanup',{ticket:result.ticket})
        }
        hint.textContent=result.message+(result.path?' · '+result.path:'')
      }catch(e){hint.textContent=e.message}
      finally{job=null;cancel.hidden=true;for(const b of controls.children)b.disabled=false}
    }
    for(const [op,label] of [['Replay','Replay recent samples'],['Private','Private ZIP'],['Sanitized','Sanitized report'],['HistoryPreview','Review history'],['Preview','Clean failed exports'],['RetryRecording','Retry recording']])
      action(controls,label,null,()=>run(op)).dataset.diag=op
    health()
  }
  function verify(section){
    const b=action(section,'Verify required files','check',async()=>{
      const start=performance.now()
      b.disabled=true
      info.textContent='Checking files…'
      log('DEBUG','Started a portable package verification.')
      try{
        info.textContent=await window.eccVerifyFiles()
        log('CONTEXT','Portable verification returned a result.')
      }catch{
        info.textContent='Verification failed. Check the package and folder permissions.'
        log('ERROR','Could not verify the portable package.')
      }finally{
        b.disabled=false
        log('PERF','Portable verification returned',performance.now()-start)
      }
    },'gs-link')
    const info=node(section,'output','gs-hint')
  }
  function render(page){
    const start=performance.now()
    log('DEBUG','Preparing the requested settings category.')
    try{renderCategory(page)}
    catch(error){
      log('ERROR','Could not display the requested settings category. No settings were written by this view.')
      throw error
    }finally{log('PERF','Rendered settings category',performance.now()-start)}
  }
  function renderCategory(page){
    current=page
    for(const b of root.querySelectorAll('.gs-menu button'))b.setAttribute('aria-pressed',String(page===b.dataset.page))
    body.replaceChildren()
    body.scrollTop=0
    const [heading,symbol]=pages[page]
    glyph(node(body,'h2','gs-heading',heading),symbol)
    let section
    if(lan&&!['general','appearance','about'].includes(page)){
      if(lan.state?.canHost&&lan.state.role==='Owner'){
        if(page==='updates')return releaseCheck()
        if(page==='browser'){
          section=card(heading,symbol,'Manage HTTPS access on the server PC.')
          if(lan.state.canManage)link(section,'Users & permissions','people',lan.users)
          return ownerAccess(section)
        }
      }
      section=card(heading,symbol,'Manage host settings on the server PC. Browser sessions keep personal preferences separate and cannot change system permissions or read stored credentials.')
      if(page==='browser'&&lan.state?.canManage)link(section,'Users & permissions','people',lan.users)
      if(page==='discord'||page==='agents'){
        if(lan.state?.role!=='Owner')node(section,'p','gs-hint','Browser access to this integration requires the Owner account.')
        else if(page==='discord')link(section,'Discord','Discord',showDiscord)
        else link(section,'AI Agents','AI Agents',showAgents)
      }
      if(page==='automation')link(section,'Operations','Operations',showOperations)
      if(page==='performance'){
        node(section,'p','gs-hint',[
          lan.state?.metrics?'Host and assigned server readings are available.':'Only assigned server readings are available.',
          lan.performanceRead?'AI Metrics shares aggregate readings only.':'AI Metrics, History and Resource planning require the Owner account.',
          'Sensor configuration stays on the server PC.'
        ].join(' '))
        link(section,'Performance','Performance',()=>showPerformance())
      }
      log('CONTEXT','Opened account-scoped settings information.')
      return
    }
    switch(page){
      case 'browser':
        browserAccess()
        break
      case 'general':
        if(lan){
          section=card('My account','user',lan.state.username+' · '+lan.state.role)
          link(section,'Account & remembered devices','user',lan.account)
          if(lan.state.canManage)link(section,'Users & permissions','people',lan.users)
          lan.draftPanel(card('Local drafts','editor','Private to this tab. Text stays on this device.'))
          break
        }
        section=card('When ECC opens','play')
        field(section,'DesktopStartup','Startup page','Choose where to land after file verification.',{options:startPages})
        field(section,'DesktopMaximized','Start maximized','Use the full desktop window on the next launch.')
        field(section,'DesktopLogsCollapsed','Start with Live Logs collapsed','The log drawer still receives messages while collapsed.')
        section=card('Notifications','terminal')
        field(section,'DesktopNotifyFailures','Show error banners','Keep failures visible in the app. Logging continues with banners off.')
        break
      case 'appearance':{
        section=card('Interface','Dashboard')
        field(section,'Theme','Color theme',lan?'Save for this account.':nativeProfiles?'Preview instantly. Save for this Windows account.':'Preview instantly. Save for this browser profile.',{options:palettes})
        if(lan)field(section,'Compact','Compact server rows','Save the layout preference for your account.')
        else field(section,'DesktopReduceMotion','Reduce motion','Limit animations and transitions.')
        const motion=node(section,'div','gs-row')
        const preview=action(motion,'Preview navigation motion',null,()=>{
          window.eccNavigation?.toggle()
          preview.setAttribute('aria-pressed',String(!!window.eccNavigation?.enabled))
        })
        preview.setAttribute('aria-pressed',String(!!window.eccNavigation?.enabled))
        preview.disabled=!window.eccNavigation
        node(motion,'small','gs-hint','This session only. Reduce motion takes priority.')
        const panel=node(body,'div')
        panel.id='personalize'
        window.eccLayout.personalize(panel)
        break
      }
      case 'curseforge': {
        section=card('CurseForge','mods','Connect Minecraft and Hytale search, server packs and updates. The saved key stays on the host.')
        if(nativeProfiles&&window.eccCurseForgeKey){
          window.eccCurseForgeKey(section)
          section.querySelector('details').open=true
        }else node(section,'p','gs-hint','Open desktop ECC on the server PC to manage the key.')
        break
      }
      case 'images': {
        section=card('Build / Repair Game Images','wrench','Choose a profile, then detect or browse for its local client folder. Repairs update cached previews immediately.')
        const options=profiles.filter(p=>['mc','hy','pz'].includes(p.id)&&p.setup?.revision)
        if(!nativeProfiles||!options.length){
          node(section,'p','gs-hint',nativeProfiles?'Add a Minecraft, Hytale or Project Zomboid profile to use this tool.':'Image repair requires the desktop app.')
          break
        }
        const picker=node(section,'select')
        picker.setAttribute('aria-label','Game image profile')
        for(const p of options)node(picker,'option','',p.profile+' ['+p.prefix+']').value=p.prefix
        const target=node(section,'div','gt')
        function show(){
          const p=options[picker.selectedIndex]
          const panel=window.gameImages.settingsPanel(p)
          target.replaceChildren(panel)
          panel.open=true
        }
        picker.onchange=show
        show()
        break
      }
      case 'servers':
        section=card('New profiles','Profiles','Review these defaults in the Create Profile wizard. Existing server profiles retain their own values.')
        field(section,'DesktopProcessPriority','Process priority','Applies when creating a profile. For existing servers, use Profile Editor → General. High priority can delay other applications.',{options:priorities})
        section=card('Per-server overrides','settings','Set launch arguments, connection credentials and monitoring thresholds in Server Manager on the selected game desktop.')
        link(section,'Open Profiles','Profiles',()=>window.openProfileWizard())
        break
      case 'automation':
        section=card('Server timers','clock','These defaults apply to ECC-managed servers. Override intervals in Server Manager. Manage individual schedules in Operations. Scheduled actions pause during session recovery.')
        field(section,'AutoSaveEnabled','Automatic saves','Individual games can manage their own saves.')
        field(section,'AutoSaveIntervalMinutes','Save every','Choose 1 to 2147483647 minutes.',{unit:'min',min:1,max:2147483647})
        field(section,'ScheduledRestartEnabled','Scheduled restarts','ECC sends in-game warnings where supported. Wait for players requires a fresh empty roster.')
        field(section,'ScheduledRestartHours','Restart every','Use hours, including fractions. Minimum interval is one second.',{unit:'hours',min:0,max:35791394,step:'any'})
        break
      case 'discord':
        section=card('Bot & channels','Discord','Manage the bot token, channel assignments, command permissions, chat and notification routes in Discord.')
        link(section,'Bot Settings','settings',()=>discordTab('Bot Settings'))
        section=card('Automated replies','commands','Edit message triggers, rich embeds, routing and optional AI replies.')
        link(section,'Manage Replies','editor',()=>discordTab('Manage Replies'))
        break
      case 'agents':
        section=card('Provider connections','AI Agents','Configure Hermes, local models, Grok, Claude and Codex. Enter API keys only in the selected provider’s connection editor.')
        link(section,'Open AI Agents','AI Agents',showAgents)
        section=card('Local activity','chart')
        field(section,'DesktopAiMonitoring','Monitor local AI','Include supported local model activity in Performance.')
        break
      case 'performance':
        section=card('Monitoring','Performance')
        field(section,'PollIntervalSeconds','Discord polling interval','Choose 1 to 2147483647 seconds between checks.',{unit:'sec',min:1,max:2147483647})
        field(section,'DesktopAiMonitoring','Monitor local AI','Include supported local model activity in Performance.')
        section=card('Resource history','chart','Review processor, memory, GPU, network and drive activity alongside individual server metrics.')
        link(section,'Open Performance','Performance',()=>perfNav.click())
        section=card('Hardware sensors','cpu','Check temperature sources and the bundled PawnIO installer.')
        action(section,'CPU sensor diagnostics','cpu',()=>window.eccPerformance.sensors(),'gs-link')
        break
      case 'logging':
        section=card('Diagnostics','terminal')
        field(section,'DebugMode','Debug logging','Include detailed internal decisions. Additional logging can increase CPU and disk use.')
        if(nativeProfiles)node(section,'p','gs-hint','Checking journal…').id='journal-health'
        if(nativeProfiles)action(section,'Desktop Journal','file',openJournal,'gs-link')
        section=card('Performance recording','chart','Desktop recordings are separate from classic REC archives. Treat diagnostic files as private.')
        field(section,'DesktopRecording','Record performance and diagnostics','Save metrics and filtered events every two seconds in Logs/Desktop/Recordings. Program shows recorded diagnostics. Debug events follow the debug setting. Full budgets move to RecordingArchive beside it. Archives use additional space. Use Review history to manage them.')
        field(section,'DesktopMultiDayBudget','Multi-day recording','Use 4 GiB instead of 1 GiB on the next recording start. Existing files stay on disk.')
        if(nativeProfiles){
          node(section,'p','gs-hint','Waiting for recording status…').id='recording-health'
          diagnostics(card('Diagnostic files','folder','Private archives and sanitized summaries are saved locally in Exports.'))
        }
        node(section,'p','gs-hint',nativeProfiles?'See Program in Live Logs for activity and errors.':'The browser stores this preference without writing any recordings.')
        break
      case 'updates':
        releaseCheck()
        section=card('Portable requirements','folder','Starting ECC checks required components before opening the desktop. Missing requirements are handled during startup.')
        if(window.eccVerifyFiles)verify(section)
        else node(section,'p','gs-hint','Open the desktop app to verify the local installation.')
        section=card('Game server updates','refresh','Use the tools on each server desktop to manage supported game updates. Hytale Manager handles downloader and server updates separately.')
        break
      case 'about':{
        section=card('Etherium Command Center','Dashboard','ECC is an unofficial, independent tool for Minecraft and other dedicated servers. Mojang and Microsoft have no affiliation with ECC and have not approved it. Discord does not sponsor or endorse ECC.')
        const mark=node(section,'div','gs-author')
        const patch=node(mark,'img')
        patch.alt='Patch'
        patch.src=document.querySelector('header img').src
        const creator=node(mark,'div')
        node(creator,'strong','','Created by Darkjesusmn')
        node(creator,'p','gs-hint',lan?'eccV1.5 · LAN':'eccV1.5 · Desktop preview')
        node(section,'p','gs-story','ECC started with a practical problem. Running several game servers meant moving between consoles, configuration files and Discord to keep players informed. ECC brings those tasks into one place, with a separate desktop for each server and shared logs for the whole fleet.')
        const connections=card('Creator links','user')
        for(const [label,url] of [
          ['GitHub','https://github.com/darkjesusmn'],
          ['Nexus Mods','https://www.nexusmods.com/profile/Darkjesusmn'],
          ['SoundCloud','https://soundcloud.com/darkjesusmn'],
          ['Twitch','https://www.twitch.tv/darkjesusmn'],
          ['YouTube','https://www.youtube.com/@darkjesusmn']
        ]){
          const row=node(connections,'div','gs-creator')
          const link=node(row,'a','gs-url',label+' ↗')
          link.href=url
          link.target='_blank'
          link.rel='noopener noreferrer'
          node(row,'small','gs-address',url)
          action(row,'Copy link','copy',async()=>{
            try{await navigator.clipboard.writeText(url);notice(label+' link copied.','ok')}
            catch{notice('Select and copy the address manually.')}
          },'gs-link').setAttribute('aria-label','Copy '+label+' link')
        }
        break
      }
    }
    log('CONTEXT','Opened '+heading+'.')
  }
  async function mount(container,page='general'){
    if(busy)return
    if(root===container&&dirty()){
      showSection(settingsNav,container)
      if(page==='updates'||page==='logging')render(page)
      return
    }
    root=container
    showSection(settingsNav,root)
    const token=++session,start=performance.now()
    log('DEBUG','Opening Global Settings and loading saved preferences.')
    root.innerHTML='<div class="gs-title"><h2>Global Settings</h2><span class="gs-state">Loading…</span></div><div class="gs-work"><div class="gs-menu" role="group" aria-label="Settings categories"></div><div class="gs-body"></div></div><div class="gs-bottom"><output role="status" class="gs-status"></output><div class="gs-actions"></div></div>'
    glyph(root.querySelector('h2'),'settings')
    const menu=root.querySelector('.gs-menu'),buttons=root.querySelector('.gs-actions')
    status=root.querySelector('.gs-status')
    body=root.querySelector('.gs-body')
    notice('Loading settings…')
    try{
      const response=lan?await lan.preferences():await window.settingsRequest('Get')
      if(token!==session)return
      accept(response)
      for(const [key,[label,symbol]] of Object.entries(pages)){
        const b=action(menu,label,symbol,()=>render(key))
        b.dataset.page=key
      }
      action(buttons,'Restore defaults','refresh',reset,'gs-reset')
      action(buttons,'Discard',null,discard,'gs-discard')
      action(buttons,'Save changes','save',save,'gs-save primary')
      notice(lan?'Save changes applies to your account preferences only.':nativeProfiles?'Global changes apply after saving.':'Preview only. Changes stay in this browser.')
      refresh()
      render(page)
    }catch(error){
      if(token!==session)return
      root.querySelector('.gs-state').textContent='Unavailable'
      // Show the same safe corrective action as the host without echoing raw exceptions.
      notice(error?.reported?error.message:'Unable to load settings. Check storage access and retry.','error')
      action(buttons,'Retry','refresh',()=>mount(root,page))
      log(error?.reported?'CONTEXT':'ERROR','Global settings could not be loaded. No defaults were written.')
    }finally{log('PERF','Loaded the settings editor',performance.now()-start)}
  }
  if(lan||!nativeProfiles)window.addEventListener('beforeunload',event=>{
    if(!lan?.ending&&(dirty()||busy)){event.preventDefault();event.returnValue=''}
  })
  return {mount,leave,openLogging:()=>mount(settingsPage,'logging'),hasDraft:()=>busy||!!dirty()}
})()


;globalThis.eccScriptTrace?.('finish','settings.js');
