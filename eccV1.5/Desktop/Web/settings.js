'use strict'
;globalThis.eccScriptTrace?.('start','settings.js');
window.eccFieldHelp?.register('global',{
  DesktopDownloadFolder:{purpose:'Use one local folder for new mod and game server downloads managed by ECC.',rule:'Choose an existing writable folder on this PC.',blank:'Use defaults restores ECC’s portable folders.',default:'ECC portable folders',example:'D:\\ECC Downloads',effect:'Save changes to apply. Existing files stay in place.',source:'Desktop/SettingsBridge.ps1 · Invoke-SettingsRequest, Desktop/LocalGuards.ps1'},
  DesktopDisabledFolder:{purpose:'Choose where to move disabled mods when the game is on another drive.',rule:'Choose an empty folder on the game drive outside games, ECC and Downloads.',blank:'Use defaults restores ECC’s portable folders for same-drive moves.',default:'ECC portable folders',example:'G:\\Disabled mods',effect:'Save changes to apply. Disable moves the original mod here. Enable returns it.',source:'Desktop/SettingsBridge.ps1 · Invoke-SettingsRequest, Desktop/ModHistory.ps1'},
  DesktopStartup:{purpose:'Choose the first page after file verification.',rule:'Required page from the list.',blank:'Choose Dashboard to return home.',default:'Dashboard',example:'Profiles',effect:'Applies on the next normal launch.',source:'Desktop/SettingsBridge.ps1 · Test-SettingValue, Desktop/Web/settings-runtime.js · eccSettingsReady'},
  DesktopMaximized:{purpose:'Use the full window when opening ECC.',rule:'On/off switch.',blank:'Off opens a normal window.',default:'On',example:'On',effect:'Applies on the next launch.',source:'Desktop/Host/DesktopPreferences.cs · ApplyPreferences'},
  DesktopLogsCollapsed:{purpose:'Hide the Live Logs drawer at startup to make room.',rule:'On/off switch.',blank:'Off leaves the drawer open.',default:'Off',example:'On',effect:'Applies on the next normal launch. Logging continues.',source:'Desktop/Web/settings-runtime.js · eccSettingsReady'},
  DesktopNotifyFailures:{purpose:'Show a banner with a link to the Program log when an error occurs.',rule:'On/off switch.',blank:'Off keeps logging without banners.',default:'On',example:'On',effect:'Applies after saving.',source:'Desktop/Web/settings-runtime.js · eccFailureNotice'},
  Theme:{purpose:'Choose a palette from the list and check its contrast.',rule:'Required palette.',blank:'Choose ECC Original to reset.',default:'ECC Original',example:'Inferno',effect:'Preview now. Save to keep it for this account.',source:'Desktop/SettingsBridge.ps1 · Get-PublicValues, Desktop/Web/remote.js · lan.preferences'},
  Compact:{purpose:'Fit more server rows in the browser.',rule:'On/off switch.',blank:'Off uses standard spacing.',default:'Off',example:'On',effect:'Applies to your browser account after saving.',source:'Desktop/Web/remote.js · lan.preferences'},
  DesktopReduceMotion:{purpose:'Limit animations if movement makes the desktop harder to read.',rule:'On/off switch.',blank:'Off allows animations.',default:'Off',example:'On',effect:'Applies after saving and overrides the motion preview.',source:'Desktop/Web/settings-runtime.js · apply'},
  NavigationMotion:{purpose:'Try page transitions before using them for this session.',rule:'Optional toggle.',blank:'Off skips the preview.',default:'Off',example:'On',effect:'Applies now and resets next session.',depends:'Reduce motion takes priority.',source:'Desktop/Web/performance.js · eccNavigation'},
  GameImageProfile:{purpose:'Choose the saved profile whose game images you want to repair.',rule:'Choose a Minecraft, Hytale or Project Zomboid profile.',blank:'Add a compatible profile first if the list is empty.',default:'First eligible profile',example:'A Minecraft profile',effect:'Switches the repair panel immediately. Selection alone changes no files.',source:'Desktop/Web/settings.js · renderCategory'},
  DesktopProcessPriority:{purpose:'Choose a priority for new profiles. High can delay other applications.',rule:'Required choice from the list.',blank:'Default keeps the wizard preset.',default:'Default',example:'Normal',effect:'After saving, new profiles start with this choice. Edit existing profiles in Profile Editor → General.',source:'Desktop/SettingsBridge.ps1 · Test-SettingValue, Desktop/Web/wizard.js'},
  AutoSaveEnabled:{purpose:'Ask supported servers to save automatically. Leave off when the game handles saves.',rule:'On/off switch.',blank:'Off stops ECC interval saves.',default:'Off',example:'On',effect:'Applies after saving without restarting ECC.',depends:'Requires a supported save method and a profile that permits saves.',source:'Desktop/RoutinePolicy.ps1, Desktop/Host/Unattended.cs · ApplyAutomation'},
  AutoSaveIntervalMinutes:{purpose:'Choose how often ECC asks a running server to save. Use a shorter interval if losing recent play would be costly.',rule:'Required · 1 to 2,147,483,647 whole minutes.',blank:'Enter a value even when automatic saves are off.',default:'30 min',example:'15 min',effect:'Saving updates servers with automatic saves on. Profile overrides take priority.',source:'Desktop/SettingsBridge.ps1 · Test-SettingValue, Desktop/RoutinePolicy.ps1'},
  ScheduledRestartEnabled:{purpose:'Restart eligible servers at regular intervals. Check player warnings and schedules first.',rule:'On/off switch.',blank:'Off stops interval restarts.',default:'Off',example:'On',effect:'Saving can make a running server due for restart. A zero interval becomes 6 hours when switched on.',depends:'Profiles must allow restarts. Wait for players requires a fresh empty roster.',source:'Desktop/RoutinePolicy.ps1, Desktop/Web/settings.js · field'},
  ScheduledRestartHours:{purpose:'Choose the restart interval measured from server start. Allow time for players to leave.',rule:'Required · 1 second (1/3600 h) to 35,791,394 hours. Fractions allowed.',blank:'Enter 0 only when restarts are off.',default:'0 h',example:'6.5 h',effect:'Saving updates servers with scheduled restarts on. Profile overrides take priority.',source:'Desktop/SettingsBridge.ps1 · Test-SettingValue, Desktop/RoutinePolicy.ps1'},
  PollIntervalSeconds:{purpose:'ECC checks one channel at a time and waits at least 750 ms between scheduled checks. Slow responses and Discord retry delays can make checks take longer.',rule:'Required · Whole seconds starting at 1.',maximum:2147483647,blank:'Enter a value even when Discord is off.',default:'2 seconds',example:'5 seconds for less frequent checks',effect:'Applies after saving.',source:'Desktop/SettingsBridge.ps1 · Test-SettingValue, Desktop/Host/DiscordChannel.cs · PollLoop'},
  DesktopAiMonitoring:{purpose:'Include supported local model activity in Performance.',rule:'On/off switch.',blank:'Off skips local AI monitoring.',default:'On',example:'Off if you use only cloud providers',effect:'Applies after saving.',source:'Desktop/Host/DesktopPreferences.cs · ApplyPreferences'},
  DebugMode:{purpose:'Use briefly to investigate a problem. Extra detail uses CPU and disk space.',rule:'On/off switch.',blank:'Off keeps the other levels.',default:'Off',example:'On while troubleshooting',effect:'Review and confirm to apply immediately without restarting servers.',source:'Desktop/SettingsBridge.ps1 · Invoke-SettingsRequest, Desktop/Host/DesktopPreferences.cs · ApplyPreferences'},
  DesktopRecording:{purpose:'Save performance samples and filtered events every two seconds.',rule:'On/off switch.',blank:'Off stops new samples and keeps previous files.',default:'Off',example:'On during troubleshooting',effect:'Applies after saving. Check REC now for successful writes.',depends:'Debug events follow Debug logging.',source:'Desktop/Host/DesktopPreferences.cs · ApplyPreferences, Desktop/Web/settings.js · diagnostics'},
  DesktopMultiDayBudget:{purpose:'Allow 4 GiB for a longer recording when disk space permits.',rule:'On/off switch.',blank:'Off uses 1 GiB.',default:'Off',example:'On for a longer session',effect:'After saving, applies at the next recording start. Existing files stay on disk.',source:'Desktop/Host/DesktopPreferences.cs · ApplyPreferences'},
  LanAddress:{purpose:'Choose the server PC’s private IPv4 address on the trusted LAN.',rule:'Required address from the list.',blank:'If missing, reconnect the adapter and refresh.',default:'No saved address',example:'192.168.1.20',effect:'Used when browser access next starts.',depends:'Requires an Owner and a private network adapter.',source:'Desktop/Host/LanEndpoint.cs · IsAvailable, Desktop/Host/LanBridge.cs · AttachLan'},
  LanPort:{purpose:'Choose a free TCP port for HTTPS. Include it in the browser address.',rule:'Required whole number from 1024 to 65535.',blank:'Enter a port before checking or saving.',default:'58443',example:'58443',effect:'Used when browser access next starts.',source:'Desktop/Host/LanEndpoint.cs · Validate'},
  LanAliases:{purpose:'Type ecc.local for automatic discovery on compatible devices or ecc.home.arpa for router DNS.',rule:'Optional. Up to six comma-separated names, 110 characters each before .home.arpa and 63 per label.',blank:'Blank uses only the IP address.',default:'No names',example:'Game Room',effect:'Used when browser access next starts. Verify the certificate again.',source:'Desktop/Web/settings.js · eccLanNames, Desktop/Host/LanEndpoint.cs · Validate'},
  LanAutoStart:{purpose:'Start browser access when ECC opens on the configured LAN.',rule:'On/off switch.',blank:'Off requires manual startup.',default:'Off',example:'Off',effect:'Applies on the next ECC launch. Stop also turns this off.',depends:'Requires the saved address and adapter.',source:'Desktop/Host/LanBridge.cs · AttachLan'},
  OwnerPassword:{purpose:'Confirm this host action with your ECC Owner sign-in password.',rule:'Required for this confirmation.',blank:'Cancel to leave the host unchanged.',default:'Empty',example:'Your current ECC password',effect:'Used for this request and cleared when the dialog closes.',source:'Desktop/Web/settings.js · confirmHost, Desktop/Host/LanConsole.cs'},
  ReleaseChannel:{purpose:'Choose Stable for normal use or Beta to try prereleases.',rule:'Required choice of Stable or Beta.',blank:'Select Stable if unsure.',default:'Stable',example:'Stable',effect:'Saves separately on change. The next check uses this channel.',source:'Desktop/Host/EccUpdates.cs · SaveAsync'},
  ReleaseAutomatic:{purpose:'Check the selected channel for new ECC versions in the background.',rule:'On/off switch.',blank:'Off leaves Check now available.',default:'On',example:'On',effect:'Saves separately on change. Installation still needs approval.',source:'Desktop/Host/EccUpdates.cs · SaveAsync'},
  ReleaseDownload:{purpose:'Download and verify an available package after a successful check.',rule:'On/off switch.',blank:'Off lets you download manually.',default:'On',example:'Off',effect:'Saves on change. Applies to manual and automatic checks without installing.',source:'Desktop/Host/EccUpdates.cs · Run'}
});
// Never navigate to a pasted origin. Convert its label into a private alias.
function eccLanNames(value){
  const names=[]
  for(const input of value.split(',').map(s=>s.trim()).filter(Boolean)){
    if(/[\p{Cc}\\]/u.test(input)||/^[a-z][a-z0-9+.-]*:\/\//i.test(input)&&!/^https?:\/\//i.test(input))
      throw Error('Enter a browser name or an HTTP or HTTPS address.')
    const raw=input.replace(/^https?:\/\//i,'').split(/[/?#]/)[0].replace(/:\d+$/,'').replace(/\.+$/,'')
    if(/[@:\\]/.test(raw))throw Error('Enter just a name without credentials, for example My Game Room.')
    if(/^\d+(?:\.\d+){3}$/.test(raw))throw Error('Choose the numeric address under Server LAN address. Leave Browser name blank to use only that address.')
    const automatic=/\.local$/i.test(raw)
    if(automatic&&!/^(?!localhost\.local$)[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.local$/i.test(raw))throw Error('Use one label such as ecc.local.')
    const name=raw.toLowerCase().replace(/(?:\.home\.arpa|\.local|\.lan)$/,'')
      .normalize('NFKD').replace(/[\u0300-\u036f]/g,'').split('.').map(part=>part.replace(/[^a-z0-9-]+/g,'-').replace(/^-+|-+$/g,'')).filter(Boolean).join('.')
    if(!name||name==='home.arpa'||name.length>110||name.split('.').some(part=>part.length>63))throw Error('Use a shorter name with letters or numbers, for example Game Room.')
    names.push(name+(automatic?'.local':'.home.arpa'))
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
    ...(!lan&&nativeProfiles?{downloads:['Downloads','folder'],disabledMods:['Disabled mods','folder']}:{}),
    curseforge:['CurseForge','mods'],
    images:['Game images','wrench'],
    servers:['Server defaults','Profiles'],
    automation:['Automations','clock'],
    browser:['Browser access','net'],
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
  // Browser access saves separately. Retain the actual controls only for this
  // settings session. Password dialogs stay modal and are never cached.
  let accessDraft
  const accessLocked=()=>!!(accessDraft?.pending||accessDraft?.panel.querySelector('dialog[open]'))
  const addressChanged=()=>accessDraft?.fields?.some(([el,value])=>(el.type==='checkbox'?el.checked:el.value)!==value)
  function accessChanged(){
    if(!accessDraft)return false
    return addressChanged()||
      !!accessDraft.panel.querySelector('.lu-account input:checked,.lan-users dialog[open]')
  }
  const pending=()=>!!(dirty()||busy||accessChanged()||accessDraft?.pending)
  function monitorAccess(panel){
    accessDraft={panel,owner:lan?.state?.username}
    for(const event of ['input','change','accountClosed','toggle'])panel.addEventListener(event,()=>{
      if(accessDraft?.panel===panel)refresh()
    },true)
  }
  function watchAddress(...fields){
    accessDraft.fields=fields.map(el=>[el,el.type==='checkbox'?el.checked:el.value])
    refresh()
  }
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
    const changed=!!dirty(),access=accessChanged(),any=pending()
    if(!lan&&nativeProfiles && root.dataset.pending!==String(any)){
      root.dataset.pending=String(any)
      window.chrome.webview.postMessage({type:'settings.draft',pending:any})
    }
    root.querySelector('.gs-state').textContent=busy?'Saving…':changed?'Unsaved changes':access?'Browser access draft':lan?'My account':nativeProfiles?'Desktop':'Browser preview'
    root.querySelector('.gs-state').classList.toggle('pending',!!(changed||access))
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
  const checks={
    Theme:['appearance',v=>palettes.includes(v)||!lan&&!nativeProfiles&&legacy.includes(v),
      'Choose a listed color theme to save. Legacy palettes are preview only on the desktop.'],
    Compact:['appearance',v=>typeof v==='boolean','Choose on or off for compact server rows.'],
    DesktopStartup:['general',v=>startPages.includes(v),'Choose a listed startup page.'],
    DesktopProcessPriority:['servers',v=>priorities.includes(v),'Choose a listed process priority.'],
    PollIntervalSeconds:['performance',v=>Number.isInteger(v)&&v>=1&&v<=2147483647,
      'Enter a whole number of seconds from 1 to 2147483647.'],
    AutoSaveIntervalMinutes:['automation',v=>Number.isInteger(v)&&v>=1&&v<=2147483647,
      'Enter a whole save interval from 1 to 2147483647 minutes, even when off.'],
    ScheduledRestartHours:['automation',v=>Number.isFinite(v)&&((!draft.ScheduledRestartEnabled&&v===0)||(v>=1/3600&&v<=35791394)),
      'Enter restart hours from one second (about 0.000278 hours) to 35791394 hours, or 0 only when off.']
  }
  function correction(key){
    const check=checks[key]
    return check&&!check[1](draft[key])?check[2]:''
  }
  function validate(){
    for(const [key,[page]] of Object.entries(checks)){
      if(!Object.hasOwn(draft,key))continue
      const reason=correction(key)
      if(!reason)continue
      if(current!==page)render(page)
      notice(reason,'error')
      body.querySelector('[name="'+key+'"]')?.focus()
      return false
    }
    return true
  }
  let reviewingSave=false
  async function save(){
    if(busy||reviewingSave||!dirty()||!validate())return false
    if(draft.DebugMode!==saved.DebugMode){
      reviewingSave=true
      const stamp=window.eccDraftGeneration(),revisionAtReview=revision
      const running=profiles.filter(p=>p.online).map(p=>p.profile+' ['+p.prefix+']')
      let result
      try{result=await window.eccPatch.ask({title:'Change debug logging?',tone:'warning',
        message:'Logging changes apply immediately. ECC and the game servers will not restart.'+
          (running.length?'\n\nServers staying online\n'+running.join('\n'):'\nNo servers currently reported online.')+
          (draft.DebugMode?'\n\nDetailed logs may increase CPU and disk use.':''),
        choices:[{value:'cancel',label:'Cancel'},{value:'save',label:'Save changes'}]})
      }finally{reviewingSave=false}
      if(result!=='save'||busy||revision!==revisionAtReview||window.eccDraftGeneration()!==stamp){
        log('CONTEXT','Debug preference review ended without saving. Existing servers were left running.')
        return false
      }
    }
    const start=performance.now(),token=session
    busy=true
    refresh()
    function outcome(state,reason,journal){
      if(window.eccFeedback){
        notice()
        window.eccFeedback(status,{state,title:'Save preferences',reason,started:start,journal})
      }else notice(reason,state==='complete'?'ok':state==='pending'?'':'error')
    }
    outcome('pending',lan?'Waiting for your account settings to be saved.':'Checking the current settings revision and saving your changes.')
    log('DEBUG','Sending the current draft and its saved revision for validation.')
    try{
      const result=lan?await lan.preferences(draft,saved):await window.settingsRequest('Save',{values:Object.fromEntries(Object.entries(draft).filter(([key,value])=>saved[key]!==value)),revision})
      if(token!==session)return false
      accept(result)
      render(current)
      outcome('complete',lan?'Saved to your browser account.':nativeProfiles?'Settings saved and checked.':'Saved in the browser preview.')
      log('CONTEXT','Settings saved and read back.')
      return true
    }catch(e){
      if(token===session){
        const changed=/changed|stale|newer revision/i.test(e?.message||'')
        outcome(changed?'stale':e?.interrupted||lan?'interrupted':'failed',
          (e?.reported&&e.message?e.message:changed?'Saved settings changed. Compare the current values before retrying.':
            'Save unconfirmed. Check the saved values before retrying.')+' Your edits are still here.',e?.journal)
      }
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
    if(busy||accessLocked())return
    if(dirty()){
      const answer=await question('Keep your changes?',lan?'You have unsaved account preferences. Local drafts stay in this tab.':'You have unsaved global settings. Desktop layouts are saved separately.',[['cancel','Cancel'],['discard','Discard'],['ok','Save']])
      if(answer==='discard')discard()
      else if(answer!=='ok'||!await save())return
    }
    if(accessChanged()){
      const answer=await question('Leave Browser access?','Browser address changes and account selections are separate from preferences. Return to Browser access to review them or discard them before leaving.',[['cancel','Return to Browser access'],['discard','Discard']])
      if(answer!=='discard'){render('browser');return}
      // The destination can still cancel (for example an exit review).
      // Restore visible controls too, without another host request.
      if(current==='browser'&&accessDraft){
        for(const [field,value] of accessDraft.fields||[]){
          if(field.type==='checkbox')field.checked=value
          else field.value=value
        }
        accessDraft.fields?.[0]?.[0].dispatchEvent(new Event('input'))
        const all=accessDraft.panel.querySelector('.lan-users > .lu-row input[type="checkbox"]')
        if(all){all.checked=false;all.dispatchEvent(new Event('change'))}
      }else accessDraft=null
      refresh()
    }
    fn()
  }
  // Route only navigation through the guard. Live Logs remains usable.
  document.addEventListener('click',event=>{
    if(!root||root.hidden||!event.target.closest)return
    const target=event.target.closest('nav button,#personalize .personal-head button,#personalize .personal-grid article:first-child button:first-of-type')
    if(!target)return
    if(target===settingsNav||pending()||accessLocked()){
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
    const section=node(current==='browser'&&accessDraft?accessDraft.panel:body,'article','gs-card')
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
      window.eccFieldHelp?.(password,'OwnerPassword')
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
    const panel=card('ECC updates','refresh')
    if(!lan&&(!nativeProfiles||!window.diagnosticsRequest)){
      node(panel,'p','gs-hint','Open the desktop app to check for ECC releases.')
      return
    }
    panel.classList.add('gs-release')
    const versions=node(panel,'div','gs-up-versions')
    function version(label,value){
      const item=node(versions,'div')
      node(item,'small','',label)
      return node(item,'strong','',value)
    }
    const installed=version('Installed',installedVersion||'Unknown')
    const available=version('Available','Checking…')
    const activeChannel=version('Channel','Checking…')
    const summary=node(panel,'p','gs-up-notes')
    const release=node(panel,'details')
    node(release,'summary','','Release notes & changelog')
    const notes=node(release,'p','gs-hint')
    const tools=node(panel,'div','gs-actions gs-up-tools')
    node(panel,'p','gs-hint','Installation requires Owner confirmation and restarts ECC. Downloading alone leaves ECC running.')
    const status=node(panel,'output','gs-status')
    status.setAttribute('role','status')
    const activity=node(panel,'div','gs-status gs-feedback')
    const verification=node(panel,'output','gs-status')
    verification.setAttribute('role','status')
    const handoff=node(panel,'div','gs-status gs-feedback')
    const ready=node(panel,'section','gs-up-ready')
    node(ready,'h4','','Before restarting')
    const services=node(ready,'p','gs-hint','Waiting for the host to report REC and browser access.')
    const blocker=node(ready,'p','gs-up-blocker','Restart readiness is unknown.')
    const detail=node(panel,'p','gs-hint')
    const preferences=node(panel,'section','gs-up-section')
    node(preferences,'h4','','Update preferences')
    node(preferences,'p','gs-hint','These settings save immediately and separately from your other edits.')
    const prefs=node(preferences,'div','gs-actions')
    prefs.classList.add('gs-release-prefs')
    const channel=node(node(prefs,'label','gs-access-field','Release channel'),'select')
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
    const cancel=action(tools,'Cancel','',()=>request('CancelUpdate'))
    const install=action(tools,'Install download','',()=>review('download',install))
    const fetchPackage=action(tools,'Download','',()=>request('DownloadRelease'))
    const check=action(tools,'Check now','refresh',()=>request('CheckRelease'))
    const later=action(tools,'Later','',()=>request('LaterRelease'))
    storageReview()
    const files=node(panel,'section','gs-up-section')
    node(files,'h4','','File verification and repair')
    node(files,'p','gs-hint',lan?'Use the server PC to verify required files and run startup repair.':
      'Check for missing or empty runtime files. Restart ECC to run startup repair. This check does not verify game servers.')
    const records=node(panel,'section','gs-up-section')
    node(records,'h4','',lan?'History and recovery':'History, offline installation and rollback')
    const past=node(records,'details')
    node(past,'summary','','Update history')
    const history=node(past,'p','gs-hint')
    const location=node(records,'details')
    node(location,'summary','','Package and backup locations')
    node(location,'p','gs-hint','Verified packages stay in Requirements/Updates. Keep Backups/EccUpdates for ECC recovery. Game downloads and staging use Requirements/GameWork. ECC does not back up game servers. If a restart is interrupted, check update history and follow the recovery instructions on the server PC.')
    const offlineGuide=node(records,'p','gs-hint',lan?'Offline packages and rollback require the server PC. Sign back in after restart and verify the installed version.':
      'Verify an offline ZIP with its matching manifest and signature. Installation and rollback both require separate confirmation and restart ECC.')
    const secondary=node(records,'div','gs-actions')
    const offline=action(secondary,'Verify offline package','',()=>request('VerifyOffline'))
    const local=action(secondary,'Install offline','',()=>review('offline',local))
    const rollback=action(secondary,'Roll back','',()=>review('rollback',rollback))
    if(lan)for(const item of [offline,local,rollback])item.remove()
    function overview(r){
      const primary=r.busy?cancel:r.staged&&r.version?install:r.canDownload?fetchPackage:check
      for(const b of [check,fetchPackage,cancel,install]){
        const cls=b===primary?'primary':''
        if(b.className!==cls)b.className=cls
      }
      updateDisplayText(installed,r.installedVersion||installedVersion||'Unknown')
      updateDisplayText(activeChannel,r.channel||'Unknown')
      updateDisplayText(available,r.version&&r.newer!==false?r.version:
        r.busy?'Checking…':r.error?'Unknown':r.newer===false&&r.version?'No newer version':'Not confirmed')
      const text=(r.notes||'').trim()
      const first=text.split(/\r?\n/,1)[0]
      const brief=first.length>180?first.slice(0,180)+'…':first
      updateDisplayText(summary,'Release notes · '+(brief||'No release notes available.'))
      release.hidden=text===brief
      updateDisplayText(notes,text)
      const state=r.readiness
      updateDisplayText(services,'REC · '+(state?.recording||'Unknown')+'  ·  Browser access · '+(state?.browser||'Unknown')+
        '  ·  ECC finishes active recording before restart.'+(state?.browser==='On'?' Connected browsers will disconnect.':''))
      const reason=state?.blocker||(!lan&&window.eccUpdateBlocker?.())||''
      updateDisplayText(blocker,reason?reason+(r.canDownload&&!r.busy?' You can still download the update.':''):
        state?'ECC will recheck server activity and permissions before installing.':'Restart readiness is unknown. Check the host before installing.')
      if(!lan)updateDisplayText(offlineGuide,'Verify an offline ZIP with its matching manifest and signature. Installation and rollback both require separate confirmation and restart ECC.'+
        (state?.offlineBlocker?' '+state.offlineBlocker:''))
    }
    function display(host,state,title,reason,started,journal,counts={}){
      if(!window.eccFeedback)return
      window.eccFeedback(host,{state,title,reason,started,journal,...counts})
      const fallback=host===activity?status:verification
      host.dataset.kind=fallback.dataset.kind==='error'||state==='failed'?'error':''
      fallback.dataset.kind=''
      fallback.hidden=true
    }
    function storageReview(){
      if(lan&&(!lan.state?.canHost||lan.state.role!=='Owner'))return
      const box=node(panel,'details','gs-storage')
      node(box,'summary','','Storage & recovery')
      node(box,'p','gs-hint','Read-only review of ECC and saved local server folders. Sizes count logical bytes per file path. ECC updates back up only files inside ECC.')
      const row=node(box,'div','gs-actions')
      const button=action(row,'Review storage','',scan)
      const state=node(row,'output','gs-status','Review storage to estimate update space. No files will change.')
      state.setAttribute('role','status')
      const results=node(box,'div')
      const valid=n=>Number.isSafeInteger(n)&&n>=0
      function size(n){
        if(!valid(n))return 'Unknown'
        let unit=0
        while(n>=1024&&unit<5){n/=1024;unit++}
        return n.toLocaleString(undefined,{maximumFractionDigits:2})+' '+['B','KiB','MiB','GiB','TiB','PiB'][unit]
      }
      function render(r){
        const complete=r.complete===true&&r.skipped===0
        const ready=complete&&r.pending===false&&valid(r.peakBytes)&&valid(r.availableBytes)
        const fits=ready&&r.availableBytes>=r.peakBytes
        state.dataset.kind=fits?'ok':'error'
        state.textContent=r.pending?'Recovery pending. Keep the backup and recovery record.':
          !complete?'Incomplete review. Check skipped entries and local access before relying on totals.':
          !ready?'Update space is unknown.':fits?'Available space covers the estimate. Installation still requires confirmation.':
          'Insufficient space for the estimate. Another '+size(r.peakBytes-r.availableBytes)+' is needed.'
        const stats=node(results,'div','gs-storage-stats')
        function metric(title,value,hint){
          const cell=node(stats,'div')
          node(cell,'span','',title)
          node(cell,'strong','',value)
          node(cell,'small','',hint)
          return cell
        }
        const drive=metric('ECC drive',size(r.freeBytes)+' free',size(r.usedBytes)+' used of '+size(r.totalBytes)+' · '+size(r.availableBytes)+' available to ECC')
        if(valid(r.usedBytes)&&valid(r.totalBytes)&&r.totalBytes){
          const bar=node(drive,'progress')
          bar.max=r.totalBytes
          bar.value=r.usedBytes
          bar.setAttribute('aria-label','ECC drive space used')
        }
        metric('Download',size(r.staged?0:r.downloadBytes),r.staged?'Already staged':r.archiveKnown?'Package and verification files':'Maximum ZIP and verification files')
        metric('Estimated extra space at peak',size(r.peakBytes),r.staged?'Verified package expansion, ECC backup and temporary restore.':'Before download, allowing for maximum expansion, ECC backup and temporary restore.')
        node(results,'p','gs-hint','Reviewed at '+new Date().toLocaleTimeString()+'. Review again after downloads or changes to files or update preferences.')
        const games=r.games
        if(games?.available){
          for(const d of games.drives){
            metric('Server drive '+d.drive,size(d.freeBytes)+' free',size(d.usedBytes)+' used of '+size(d.totalBytes)+' · '+size(d.logicalBytes)+' in saved server folders')
          }
          if(games.skipped)node(results,'p','gs-hint','Partial game inventory · '+games.skipped+' skipped. Check Profiles for invalid or missing launchers, unavailable folders, links or network locations.')
        }else if(complete&&!r.pending){
          node(results,'p','gs-hint','Server folders unavailable. Only ECC was measured. Refresh Profiles and review again.')
        }
        node(results,'p','gs-storage-preview','Cleanup preview · '+(complete&&r.pending===false&&valid(r.cacheBytes)?
          size(r.cacheBytes)+' of cached packages to review. Keep them for offline repair. Nothing will be removed.':'Unavailable. Keep all files.')+
          ' Classic logs, active transactions and rollback copies stay protected.')
        const groups=node(results,'details')
        node(groups,'summary','','Storage by category · '+size(r.logicalBytes)+' · '+r.files+' files · '+r.skipped+' skipped')
        for(const c of r.categories){
          const group=node(groups,'details')
          const summary=node(group,'summary','',c.label)
          node(summary,'span','',size(c.bytes)+' · '+c.files+' files')
          node(group,'p','gs-hint','Owner · '+c.owner+'\nRetention · '+c.retention+'\nRecovery · '+c.recovery)
        }
        if(games?.available){
          const servers=node(results,'details')
          node(servers,'summary','','Server folders outside ECC · '+size(games.logicalBytes)+' · '+games.files+' files')
          node(servers,'p','gs-hint',games.folders+' distinct folders · '+games.shared+' shared or nested references counted once · '+games.included+' inside ECC already covered.\n'+
            'Recognized save folders · '+size(games.worldBytes)+'\nRecognized mod folders · '+size(games.modBytes)+'\nOther server files · '+size(games.logicalBytes-games.worldBytes-games.modBytes)+'\n'+
            'Owner · Server owner. Preserve these folders and back them up separately. Restore matching worlds, mods and settings with the server stopped. Saves outside the selected server folders and network paths are excluded.')
        }
      }
      async function scan(){
        if(button.disabled||!panel.isConnected)return
        button.disabled=true
        results.replaceChildren()
        state.dataset.kind=''
        state.textContent='Reviewing storage…'
        try{
          // Both host bridges enforce timeouts. Keep this independent of UpdateStatus polling.
          const r=lan?await lan.host('StorageReview'):await window.diagnosticsRequest('StorageReview')
          if(!panel.isConnected)return
          if(r?.ok===true)render(r)
          else{
            state.dataset.kind='error'
            state.textContent=r?.message||'Storage review unavailable.'
          }
        }catch{
          results.replaceChildren()
          state.dataset.kind='error'
          state.textContent='Storage review failed. Check the host connection and retry.'
        }finally{button.disabled=false}
      }
    }
    const date=value=>value?new Date(value).toLocaleString():'Never'
    const controls=[channel,automatic,download,check,fetchPackage,later,offline,install,local,rollback]
    let lockReason
    function lock(disabled,reason='Wait for the current update request to finish.'){
      for(const control of controls)control.disabled=disabled
      const message=disabled?reason:''
      if(lockReason===message)return
      lockReason=message
      const note=lan?'Confirm changes with your Owner password.':''
      for(const [input,key] of [[channel,'ReleaseChannel'],[automatic,'ReleaseAutomatic'],[download,'ReleaseDownload']])
        window.eccFieldHelp?.(input,key,{note,disabled:message})
    }
    let timer,sequence=0,submitting=false,observedStart,observedRequest,stopping=false,reviewPending=false,awaitingRestart
    // Scheduled checks, manual downloads and reconnects all use the same
    // snapshot. Never infer work done from a timer or a previous package.
    function showUpdate(r,op,started){
      if(!window.eccFeedback)return
      const now=performance.now()
      if(r.postponed){
        display(handoff,'interrupted','Install ECC',r.message,awaitingRestart??now)
        awaitingRestart=undefined
        window.eccFeedback(activity,null)
        status.hidden=true
        return
      }
      if(r.busy&&(!observedStart||observedRequest!==r.requestId))observedStart=started
      if(r.busy)observedRequest=r.requestId
      const since=r.requestId&&Number.isFinite(r.elapsedMs)?now-r.elapsedMs:observedStart||started
      const message=r.message||'Checking update status…'
      const bytes=/^Downloading ECC update \(\d+%, (\d+) of (\d+) bytes\)/.exec(message)
      const percent=/^Downloading ECC update \((\d{1,3})%/.exec(message)
      const counts=bytes?{done:Number(bytes[1]),total:Number(bytes[2]),unit:'bytes'}:
        percent?{done:Number(percent[1]),total:100,unit:'%'}:{}
      const cancelled=/cancelled|interrupted/i.test(message)
      const state=r.error?'failed':!r.ready?'pending':r.busy?stopping?'pending':'progress':cancelled?'interrupted':'complete'
      const journal=r.error?(r.requestId?'ECC Updates · request '+r.requestId:'ECC Updates'):undefined
      if(r.busy||r.error||!r.ready||r.requestId||observedStart!=null||op!=='UpdateStatus'){
        display(activity,state,op==='SaveUpdatePreferences'?'Update preferences':'ECC updates',
          stopping&&r.busy?'Cancellation requested. Waiting for the host to finish.':status.textContent||message,since,journal,counts)
      }else{
        window.eccFeedback(activity,null)
        status.hidden=false
      }
      if(!r.busy){observedStart=undefined;stopping=false}
    }
    function offer(button,label,version){
      button.hidden=!version
      button.dataset.version=version||''
      if(version)updateDisplayText(button,label+' · '+version)
    }
    async function review(source,button){
      const version=button.dataset.version
      if(button.disabled||button.hidden||!version||submitting||reviewPending)return
      if(source==='download'){
        panel.insertBefore?.(verification,ready)
        panel.insertBefore?.(handoff,ready)
      }else records.append(verification,handoff)
      reviewPending=true
      lock(true)
      clearTimeout(timer)
      ++sequence
      const rollback=source==='rollback'
      const op=rollback?'RollbackUpdate':'InstallUpdate'
      const review=lan?{}:window.eccUpdateReview?.(op)
      // Only fixed descriptions are buffered until the host issues a browser
      // request number. Local cancellation never reaches the host.
      const waiting=[]
      const trace=(level,text,ms)=>{
        try{
          const area=lan?'Browser update admission':'ECC Updates · '+op
          if(lan&&!review.id&&level!=='PERF'){waiting.push([level,text,ms]);return}
          const id=review?.id||sequence
          for(const [kind,note,time] of waiting.splice(0))window.eccDiagnostic?.(kind,area,source+' · '+note,time,id)
          window.eccDiagnostic?.(level,area,source+' · '+text,ms,id)
        }catch{} // A diagnostic sink must never change an approval decision.
      }
      const reviewStart=performance.now()
      const stage=(state,message,journal)=>display(handoff,state,rollback?'Roll back ECC':'Install ECC',message,reviewStart,journal)
      stage('waiting','Review the selected version and confirm before ECC continues.')
      if(lan){
        try{
          trace('DEBUG','Checking browser approval.')
          const password=await confirmHost(panel,'Install ECC '+version+' and restart the host? ECC will finish REC and disconnect browsers. Windows may ask for local approval of hardware monitoring after restart. Only someone at the server PC can approve it. If browser access does not restart automatically, reopen it on the server PC. Sign back in and verify the installed version in Updates & files.')
          if(!password||!panel.isConnected||root.hidden||current!=='updates'){
            trace('CONTEXT','Cancelled before submitting.')
            stage('interrupted','Review cancelled. No request was sent.')
            return
          }
          trace('CONTEXT','Requested installation from the host.')
          status.textContent='Requesting installation…'
          stage('pending','Waiting for the server PC to check the selected version and current activity.')
          const result=await lan.host('InstallUpdate',{version,password},review)
          awaitingRestart=reviewStart
          status.textContent=result.message
          stage('pending',result.message)
        }catch(error){
          trace('ERROR','Browser installation was not confirmed. Check host status and update history.')
          status.textContent=error.message+' Installation unconfirmed. Sign back in if needed and check the installed version and update history before retrying.'
          stage('interrupted','Installation unconfirmed. Reconnect and check the installed version and update history before retrying.',
            review.id?'Browser update admission · request '+review.id:undefined)
        }finally{
          reviewPending=false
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
          message:(source==='download'?'Keep servers stopped. ':'Keep servers stopped and browser access off. ')+
            (rollback?'ECC will check the rollback selection and ask for final approval. After approval ECC will finish REC, restore application files and restart. ':
              'ECC will verify the package and ask for final approval. After approval ECC will finish REC, disconnect browsers, back up ECC files and restart. Game server files are excluded. ')+
            'Windows may ask someone at the server PC to approve hardware monitoring after restart. Without approval, CPU temperature and per-server disk tracing may be unavailable.',
          choices:[{label:'Cancel',value:'cancel'},{label:'Review and verify',value:'yes'}]
        })
        if(choice!=='yes'||!panel.isConnected||root.hidden||current!=='updates'){
          trace('CONTEXT','Cancelled before submitting.')
          stage('interrupted','Review cancelled. No request was sent.')
          return
        }
        const blocked=window.eccUpdateBlocker()
        if(blocked)throw Error(blocked)
        trace('CONTEXT','Requested verification of the reviewed version.')
        output('Checking files and server status…')
        stage('progress','Checking files and server status. ECC will ask for final approval before restarting.')
        start=performance.now()
        const result=review?await review.submit({source,version}):await window.diagnosticsRequest(op,{source,version})
        output(result.message)
        stage('pending',result.message||'Check update history after ECC restarts.')
      }catch(e){
        // The host already logged the specific safety decision. Avoid turning
        // an intentional pause or cancelled prompt into a second error.
        if(e?.reported)trace('CONTEXT','The host postponed this request. Review the reason in Updates & files.')
        else if(start===undefined)trace('CONTEXT','Desktop review stopped before contacting the installer. Check the displayed requirements.')
        else trace('ERROR','No confirmed installer response. Check the installed version and update history before trying again.')
        output(e.message||'Update failed. Review update history.',true)
        stage(/changed/i.test(e.message)?'stale':e.interrupted||e.reported||start===undefined?'interrupted':'failed',
          e.reported||start===undefined?e.message:'Installation unconfirmed. Check update history before retrying.',e.journal)
      }finally{
        reviewPending=false
        trace('PERF','Desktop review including approval and host wait.',performance.now()-reviewStart)
        if(panel.isConnected&&current==='updates')request('UpdateStatus')
      }
    }
    async function request(op){
      if(!panel.isConnected||reviewPending||submitting)return
      const started=performance.now(),write=op!=='UpdateStatus'
      if(write)submitting=true
      clearTimeout(timer)
      const id=++sequence
      const input={channel:channel.value,automatic:automatic.checked,download:download.checked}
      let delay=5000
      if(op!=='UpdateStatus'){
        lock(true)
        cancel.disabled=true
        if(op==='CancelUpdate')stopping=true
        if(op!=='VerifyOffline')display(activity,'pending','ECC updates',stopping?'Requesting cancellation…':'Waiting for the update service.',started)
      }
      try{
        if(op==='VerifyOffline'){
          records.append(verification,handoff)
          verification.dataset.kind=''
          verification.textContent='Choose a package for verification…'
          display(handoff,'waiting','Verify offline package','Choose a package. ECC will verify the signature and inventory without installing.',started)
          const result=await window.diagnosticsRequest(op)
          verification.textContent=result.message
          display(handoff,result.version?'complete':'interrupted','Verify offline package',result.message,started)
          return
        }
        let args
        if(lan&&op==='SaveUpdatePreferences'){
          display(activity,'waiting','Update preferences','Confirm the change with your Owner password.',started)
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
        lock(!r.ready||r.busy||awaitingRestart!=null&&!r.postponed,
          !r.ready?'Waiting for the update service.':r.busy?'Preferences are locked while an update task runs.':'Wait for ECC to restart before changing preferences.')
        cancel.hidden=!r.busy
        cancel.disabled=!r.busy||stopping
        fetchPackage.hidden=!r.canDownload
        later.hidden=!r.canDownload
        const transactions=r.transactions||[]
        offer(install,'Install download',r.staged&&r.version)
        offer(local,'Install offline',r.offlineVersion)
        offer(rollback,'Roll back',r.rollbackAvailable&&r.rollbackVersion)
        updateDisplayText(detail,'Last successful check · '+date(r.lastSuccess))
        status.dataset.kind=r.error?'error':''
        updateDisplayText(status,(r.version?'v'+r.version+' · ':'')+r.message)
        showUpdate(r,op,started)
        overview(r)
        updateDisplayText(history,transactions.map(t=>[date(t.timestamp),t.actor,t.version,t.outcome,t.message,t.elapsedMs+' ms'].join(' · ')).concat((r.history||[]).map(entry=>
          date(entry.timestamp)+' · '+entry.channel+(entry.version?' v'+entry.version:'')+
          ' · '+(entry.error?'Error · ':'')+entry.message
        )).join('\n')||'No update history yet.')
        if(r.busy||!r.ready)delay=500
      }catch(error){
        if(id!==sequence||!panel.isConnected)return
        delay=1000
        lock(true,'Waiting for the next successful status check.')
        updateDisplayText(services,'REC and browser access are unknown until the host responds.')
        updateDisplayText(blocker,'Status unavailable. Reconnect and check the installed version and update history.')
        updateDisplayText(available,'Unknown')
        cancel.disabled=true
        stopping=false
        const output=op==='VerifyOffline'?verification:status
        output.dataset.kind='error'
        output.textContent=error.message||'Update request failed.'
        if(op==='VerifyOffline')display(handoff,error.interrupted?'interrupted':'failed','Verify offline package',
          'Verification unconfirmed. Check the package, signature and release channel before retrying.',started,error.journal)
        else display(activity,write?'interrupted':'stale','ECC updates',
          'Status unavailable. ECC will check again without resubmitting. Review update history before retrying.',observedStart??started,error.journal)
      }finally{
        if(write)submitting=false
        if(id===sequence&&panel.isConnected&&current==='updates')
          timer=setTimeout(()=>{if(!root.hidden&&current==='updates')request('UpdateStatus')},op==='VerifyOffline'?0:delay)
      }
    }
    automatic.onchange=download.onchange=channel.onchange=()=>request('SaveUpdatePreferences')
    lock(true)
    install.hidden=local.hidden=rollback.hidden=true
    fetchPackage.hidden=later.hidden=cancel.hidden=true
    queueMicrotask(()=>request('UpdateStatus'))
    return files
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
    const preview=node(parent,'div','gs-lan-wide gs-url gs-preview-addresses')
    const hint=node(parent,'span','gs-lan-wide gs-hint')
    preview.setAttribute('aria-live','polite')
    let ready=[]
    function update(){
      ready=[]
      aliases.setCustomValidity('')
      try{ready=eccLanNames(aliases.value)}catch(error){aliases.setCustomValidity(error.message)}
      port.setCustomValidity('')
      if(!port.validity.valid)port.setCustomValidity('Enter a whole HTTPS port from 1024 to 65535, for example 58443.')
      for(const field of [picker,port,aliases])field.setAttribute('aria-invalid',String(!field.validity.valid))
      const valid=picker.value&&port.validity.valid&&aliases.validity.valid
      preview.replaceChildren()
      if(valid)for(const name of [...ready,picker.value]){
        const url='https://'+name+':'+port.valueAsNumber+'/'
        if(lan)node(preview,'div','',url)
        else addressLine(preview,url,name===picker.value?'Numeric fallback · Next start':'Browser name · Next start')
      }
      const router=ready.filter(n=>n.endsWith('.home.arpa'))
      hint.textContent=aliases.validationMessage||port.validationMessage||(!valid?'Select an available private IPv4 address from the list.':
        'ECC uses the selected HTTPS port even when you paste a different port. '+(ready.length?
        (ready.length>router.length?'ECC announces .local names automatically on the selected network while Browser access runs. Compatible devices only. Use the IP if unavailable. ':'')+
        (router.length?'ECC adds .home.arpa. Saving a name here does not register it on your router. Create a local DNS A record for each name. '+router.map(n=>n+' → '+picker.value).join(' · ')+'. Keep the HTTPS port in the browser URL only. If the name is unknown (NXDOMAIN), use the numeric link and retry after DNS is set up.':''):
        'Try ecc.local for automatic discovery or My Game Room → my-game-room.home.arpa. Leave blank to connect by IP without setting up a name.'))
    }
    for(const control of [picker,port,aliases])control.oninput=update
    update()
    return function names(){return ready}
  }
  function addressLine(parent,url,label){
    const line=node(parent,'div','gs-access-row gs-lan-wide')
    node(line,'small','',label)
    node(line,'strong','gs-url',url)
    const copy=action(line,'Copy URL',null,async()=>{
      try{await navigator.clipboard.writeText(url);copy.textContent='Copied'}
      catch{copy.textContent='Select and copy manually'}
    })
    copy.title='Copy '+label+' · '+url
  }
  function activeAddresses(parent,result){
    const urls=[...new Set([result.url,...(result.urls||[])].filter(Boolean))]
    for(const url of urls)addressLine(parent,url,url===result.url?'Numeric fallback':'Browser name')
    if(result.fingerprint)node(parent,'span','gs-lan-wide gs-address','Current certificate SHA-256 · '+result.fingerprint)
    if(result.pendingUrls?.length)node(parent,'p','gs-lan-wide gs-hint','Saved for the next start only · '+result.pendingUrls.join(' · '))
    return urls
  }
  function deviceAddress(parent,result){
    parent.replaceChildren()
    node(parent,'strong','','This browser')
    const urls=activeAddresses(parent,result)
    // Only a successful same-origin Owner response proves this page reached
    // ECC. Never fetch a draft hostname, follow redirects or send credentials.
    const index=urls.findIndex(u=>new URL(u).origin===location.origin)
    const text=index<0?'This page does not match a current address. Check Browser access on the server PC before signing in again.':
      index===0?'Connected by IP'+(urls.length>1?' · Name untested here. Keep this tab open and try the browser name in a new tab.':' · No active browser name.'):
      'Connected by name · '+location.hostname+' reached the current ECC listener. Other devices may use different DNS settings.'
    node(parent,'strong',index<0?'gs-dns-warning':'',text)
    node(parent,'p','gs-hint','Compare the certificate fingerprint with the server PC before signing in. If it differs, close the page. If the name is unknown, use the numeric fallback on this LAN and check automatic discovery for .local or router DNS for .home.arpa. Never forward this port.')
  }
  function accessGuides(ip,port,aliases,auto,disabled=''){
    for(const [control,key] of [[ip,'LanAddress'],[port,'LanPort'],[aliases,'LanAliases'],[auto,'LanAutoStart']])
      window.eccFieldHelp?.(control,key,{disabled})
  }
  function ownerAccess(panel){
    const sessionDraft=accessDraft
    const status=node(panel,'output','gs-status')
    const fields=node(panel,'div','gs-lan')
    let inputs,active
    async function request(op,args={},refreshOnly=false){
      if(sessionDraft.pending)return
      if(op!=='AccessStatus'){sessionDraft.pending=true;refresh()}
      for(const control of fields.querySelectorAll('button,input,select'))control.disabled=true
      if(inputs)accessGuides(...inputs,'Wait for Owner confirmation and the host response.')
      try{
        if(op!=='AccessStatus'){
          const password=await confirmHost(panel,op==='StopAccess'?
            'Stop browser access and disable automatic startup? Everyone will disconnect. Restart access on the server PC.':
            'Save these settings for the next start? Changing the address or disabling automatic startup may require access to the server PC.')
          if(!password||sessionDraft!==accessDraft)return
          args.password=password
        }
        status.textContent=op==='StopAccess'?'Stopping browser access…':'Contacting ECC…'
        const r=await lan.host(op,args)
        if(sessionDraft!==accessDraft||!panel.isConnected)return
        if(refreshOnly){
          deviceAddress(active,r)
          status.textContent='Connection refreshed. Saved settings and your draft are separate.'
          return
        }
        fields.replaceChildren()
        sessionDraft.fields=null
        inputs=null
        status.textContent=[r.message,r.url].filter(Boolean).join(' · ')
        if(op==='StopAccess')return
        active=node(fields,'div','gs-lan-wide gs-connection')
        deviceAddress(active,r)
        action(fields,'Refresh connection','refresh',()=>request('AccessStatus',{},true))
        const ip=input(fields,'Server LAN address','select')
        for(const address of r.addresses)ip.add(new Option(address,address))
        ip.value=r.ip
        ip.required=true
        const port=input(fields,'HTTPS port','number',r.port)
        Object.assign(port,{min:1024,max:65535,required:true})
        const aliases=input(fields,'Browser names (comma separated)','text',r.aliases.join(', '))
        const auto=input(fields,'Start automatically when ECC opens','checkbox',r.autoStart)
        inputs=[ip,port,aliases,auto]
        watchAddress(...inputs)
        node(fields,'p','gs-lan-wide gs-hint','Addresses below apply on the next start. Check the new certificate fingerprint on the server PC before trusting it. Stop disconnects everyone immediately.')
        const names=addressPreview(fields,ip,port,aliases)
        action(fields,'Save browser access',null,()=>{
          if(!ip.reportValidity()||!port.reportValidity()||!aliases.reportValidity())return
          request('SaveAccess',{ip:ip.value,port:port.valueAsNumber,aliases:names(),autoStart:auto.checked})
        },'primary')
        action(fields,'Stop browser access','stop',()=>request('StopAccess'))
      }catch(error){
        if(refreshOnly&&active)active.textContent='Current connection unconfirmed. Check the server PC or retry.'
        status.textContent=error.message
        if(!fields.childElementCount)action(fields,'Retry','refresh',()=>request('AccessStatus'))
      }finally{
        sessionDraft.pending=false
        if(sessionDraft===accessDraft)refresh()
        for(const control of fields.querySelectorAll('button,input,select'))control.disabled=false
        if(inputs)accessGuides(...inputs)
      }
    }
    request('AccessStatus')
  }
  function browserAccess(){
    const sessionDraft=accessDraft
    const panel=card('Browser access','net','Start HTTPS on a trusted private network. Stop disconnects browsers and turns off automatic startup. Revoke devices separately to forget saved sign-ins.')
    if(!nativeProfiles||typeof window.eccLanRequest!=='function'){
      node(panel,'p','gs-hint','Open ECC Desktop on the server PC to configure access and manage users.')
      return
    }
    const state=node(panel,'output','gs-status')
    state.setAttribute('role','status')
    const tools=node(panel,'div','gs-lan')
    const check=node(panel,'div','gs-connection')
    check.setAttribute('role','status')
    check.hidden=true
    function clearCheck(){
      if(check.hidden)return
      check.hidden=true
      check.replaceChildren()
      state.textContent='Settings changed. Check the new address before starting access.'
      state.dataset.kind=''
    }
    tools.addEventListener('input',clearCheck)
    function showCheck(result,ip,extra){
      const d=result.diagnosis
      state.textContent=result.message
      if(!d)return
      if(d.ip!==ip||d.port!==extra.port||!Array.isArray(d.aliases)||
        (d.aliases.length||d.state==='ok')&&JSON.stringify(d.aliases.map(a=>a.name))!==JSON.stringify(extra.aliases)){
        state.textContent='The checked address changed. Check the current settings again.'
        state.dataset.kind='error'
        return
      }
      check.hidden=false
      state.dataset.kind=d.state==='ok'?'ok':['advertised','inactive','pending'].includes(d.state)?'info':'error'
      node(check,'strong','','Server PC check · '+new Date(d.checkedMs).toLocaleTimeString())
      const labels={inactive:'Save and start Browser access to announce this name',advertised:'Announced by Windows. Check on another device',pending:'Waiting for Windows',conflict:'Already in use. Choose a different name',unavailable:'Automatic discovery unavailable. Use the numeric link',ok:'Resolves to the selected IP on this PC',missing:'Name not found on the server PC (NXDOMAIN or no record)',
        wrong:'Name points to a different address',ambiguous:'Name points to more than one address',
        timeout:'DNS lookup timed out',failed:'DNS lookup failed'}
      for(const row of d.aliases)node(check,'div',['ok','advertised','pending','inactive'].includes(row.state)?'':'gs-dns-warning',row.name+' · '+(labels[row.state]||'Unconfirmed'))
      if(d.aliases.some(a=>a.state==='wrong'||a.state==='ambiguous'))
        node(check,'strong','gs-dns-warning','Do not sign in with the affected name until the mapping is corrected.')
      const unresolved=d.aliases.filter(a=>a.state!=='ok'&&!a.name.endsWith('.local'))
      if(unresolved.length)node(check,'p','gs-hint',
        'Reserve '+ip+' on your router. Check these local DNS A records. '+unresolved.map(a=>a.name+' → '+ip).join(' · ')+
        '. Leave the port out of DNS. On the other Windows PC, run Resolve-DnsName '+unresolved[0].name+' and check that the only address is '+ip+'.')
      if(d.bound)node(check,'p','gs-hint',d.aliases.some(a=>!['ok','advertised'].includes(a.state))?
        'Use https://'+ip+':'+d.port+'/ on the other device while you fix the name. Check the certificate before signing in.':
        'Try the address in a new tab on the other device. Keep the numeric fallback open. Compare the certificate with this PC before signing in.')
      else if(d.aliases.length||d.state==='ok')node(check,'p','gs-hint','This check did not start browser access. After starting it, test from another device and compare the certificate with this PC.')
      action(check,'Retry check','refresh',()=>change('CheckAddress',ip,extra))
    }
    const accounts=card('Users & permissions','user','Changes apply immediately. Keep at least one active owner. Editing access or resetting a password signs the affected users out.')
    const list=node(accounts,'div','gs-lan')
    const help=card('Connect from another PC','Dashboard')
    const steps=node(help,'ol','gs-steps')
    node(steps,'li','','Reserve the server IP on your router. Use ecc.local for automatic discovery on compatible devices. For .home.arpa names, point a router DNS record to that IP. Check the name on another PC and keep the numeric HTTPS address for recovery.')
    node(steps,'li','','Open the exact HTTPS address shown here. Compare the certificate SHA-256 fingerprint with this PC before trusting a self-signed certificate. If it differs, close the page. Check again after changing addresses or names.')
    node(steps,'li','','Sign in separately on each new hostname. Remember only personal devices. Sign out on shared PCs.')
    node(help,'p','gs-hint','If needed, allow the selected TCP port for ECC on the Windows Private network profile, scoped to the local subnet. Do not forward the port on your router.')
    function connection(result){
      if(result.running){
        node(tools,'p','gs-lan-wide gs-hint','Address settings are locked while access is running. Stop access to edit them here. This disconnects browsers.')
        action(tools,'Stop browser access','stop',()=>change('Stop'))
        const active=new URL(result.url)
        action(tools,'Check address',null,()=>change('CheckAddress',active.hostname,{port:Number(active.port),aliases:result.aliases||[]}))
        activeAddresses(tools,result)
      }else if(result.hasOwner&&result.addresses.length){
        const picker=input(tools,'Server LAN address','select')
        picker.required=true
        for(const address of result.addresses)picker.add(new Option(address,address))
        // A saved address can disappear when adapters change. Never offer a
        // different adapter's URL until the Owner explicitly chooses it.
        if(result.ip)picker.value=result.ip
        const port=input(tools,'HTTPS port','number',result.port||58443)
        Object.assign(port,{min:1024,max:65535,required:true})
        const aliases=input(tools,'Browser name (optional, up to six separated by commas)','text',(result.aliases||[]).join(', '))
        aliases.placeholder='My Game Room'
        const auto=input(tools,'Start automatically when ECC opens','checkbox',result.autoStart)
        watchAddress(picker,port,aliases,auto)
        accessGuides(picker,port,aliases,auto)
        const names=addressPreview(tools,picker,port,aliases)
        action(tools,'Check address',null,()=>{
          if(picker.reportValidity()&&port.reportValidity()&&aliases.reportValidity())change('CheckAddress',picker.value,{port:port.valueAsNumber,aliases:names()})
        })
        action(tools,'Start browser access','play',()=>{
          if(picker.reportValidity()&&port.reportValidity()&&aliases.reportValidity())change('Start',picker.value,{port:port.valueAsNumber,aliases:names(),autoStart:auto.checked})
        },'primary')
      }
      if(!result.running&&result.autoStart)action(tools,'Disable automatic startup',null,()=>change('Stop'))
      action(tools,'Refresh','refresh',()=>change('List'))
    }
    function withProfiles(view){
      return {...view,profiles:profiles.map(({prefix,profile})=>({prefix,profile}))}
    }
    function showConnection(result){
      clearCheck()
      sessionDraft.fields=null
      tools.replaceChildren()
      connection(result)
      state.textContent=result.running?'Online · '+(result.autoStart?'Automatic startup':'Manual startup'):!result.hasOwner?'Off · Create the first owner on this PC.':result.addresses.length?'Off · Select a private LAN address.':'Off · No private IPv4 address found. Connect to a trusted LAN and refresh.'
      state.dataset.kind=result.running?'ok':''
    }
    async function change(op,ip='',extra={}){
      if(tools.inert||!panel.isConnected)return
      if(op==='List'&&accessChanged()&&await question('Refresh Browser access?','Reloading will discard the browser address draft and account selection.',[['cancel','Cancel'],['discard','Discard']])!=='discard')return
      if(op!=='List'||accessChanged()){sessionDraft.pending=true;refresh()}
      clearCheck()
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
          showCheck(result,ip,extra)
          return
        }
        showConnection(result)
        window.eccLanUsers(list,async(op,ip,data)=>{
          const result=await window.eccLanRequest(op,ip,data)
          if(panel.isConnected&&!data.preview&&!addressChanged())showConnection(result)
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
        sessionDraft.pending=false
        if(sessionDraft===accessDraft)refresh()
        log('PERF','Browser access operation '+op,performance.now()-started)
      }
    }
    change('List')
  }
  function describeField(input){
    const key=input.name,reason=correction(key),value=saved[key]
    const lines=input.closest('.gs-row').querySelector('.gs-lines')
    const note=[]
    // These inputs contain only validated global choices, numbers and switches.
    // The bridge returns effective values, including inherited preferences.
    if(key==='PollIntervalSeconds'){
      const unit=input.closest('.gs-row').querySelector('.gs-value small')
      unit.textContent=input.valueAsNumber===1?'second':'seconds'
      input.setAttribute('aria-label','Check Discord for new messages every ('+unit.textContent+')')
      note.push(checks[key][1](value)?'Saved target · '+seconds(value)+' per channel.'+(draft[key]!==value?' Unsaved edit.':''):'Saved target unavailable.')
    }else if(typeof value==='boolean'||Number.isFinite(value)||checks[key]?.[1](value))
      note.push('Last loaded · '+(typeof value==='boolean'?(value?'On':'Off'):value)+(draft[key]!==value?' · Unsaved edit':'')+'.')
    if(key==='Theme'&&!lan)note.push(nativeProfiles?'Your Windows account uses the shared theme until you save a personal theme. Legacy palettes are preview only.':'Preview preferences last until you reload or close this page.')
    if(key==='AutoSaveIntervalMinutes'&&!draft.AutoSaveEnabled)note.push('Automatic saves are off. You can still edit the interval.')
    if(key==='ScheduledRestartHours'&&!draft.ScheduledRestartEnabled)note.push('Scheduled restarts are off. You can still edit the interval.')
    if(key==='DesktopMultiDayBudget'&&!draft.DesktopRecording)note.push('Recording is off. You can still choose the next budget.')
    input.setAttribute('aria-invalid',String(!!reason))
    input.setCustomValidity(reason)
    window.eccFieldHelp?.(input,key,{host:lines,note:note.join(' '),correction:reason})
  }
  function field(section,key,label,description,opts={}){
    if(!Object.hasOwn(draft,key))return
    const row=node(section,'label','gs-row')
    const lines=node(row,'span','gs-lines')
    node(lines,'span','',label)
    if(description&&!window.eccFieldHelp?.get(key))node(lines,'small','',description)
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
      input.required=true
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
    if(key==='PollIntervalSeconds'){
      row.classList.add('gs-poll')
      lines.firstElementChild.append(cell)
    }
    describeField(input)
    input.oninput=()=>{
      draft[key]=input.type==='checkbox'?input.checked:input.type==='number'?(Number.isFinite(input.valueAsNumber)?input.valueAsNumber:null):input.value
      if(key==='Theme')window.eccPreviewTheme(draft.Theme)
      if(key==='ScheduledRestartEnabled'&&input.checked&&draft.ScheduledRestartHours===0){
        draft.ScheduledRestartHours=6
        body.querySelector('[name=ScheduledRestartHours]').value=6
      }
      describeField(input)
      const sibling={ScheduledRestartEnabled:'ScheduledRestartHours',AutoSaveEnabled:'AutoSaveIntervalMinutes',DesktopRecording:'DesktopMultiDayBudget'}[key]
      const linked=sibling&&body.querySelector('[name="'+sibling+'"]')
      if(linked)describeField(linked)
      notice()
      refresh()
    }
  }
  function link(section,title,glyph,run){
    action(section,title,glyph,()=>leave(run),'gs-link')
  }
  const seconds=value=>value+(value===1?' second':' seconds')
  function hostChanged(){
    if(!lan||!root||!body)return
    if(accessDraft&&(!lan.state?.canHost||lan.state.role!=='Owner'||lan.state.username!==accessDraft.owner)){
      accessDraft.panel.querySelector('dialog[open]')?.close()
      accessDraft=null
      refresh()
      if(current==='browser')render('browser')
    }
    if(root.hidden)return
    if(current==='logging')return refreshLanRecording()
    if(current!=='performance')return
    const summary=body.querySelector('.gs-monitor-host')
    if(!summary)return
    const owner=!lan.ending&&lan.state?.role==='Owner'&&lan.state.canHost
    const host=owner&&lan.state.hostSettings
    const poll=checks.PollIntervalSeconds[1](host?.pollSeconds)?seconds(host.pollSeconds)+' per channel':'unavailable'
    const ai=typeof host?.monitorAi==='boolean'?(host.monitorAi?'On':'Off'):'unavailable'
    const text=!owner?'Only an Owner can review host settings.':!host?'Host settings unavailable. Waiting for a current connection.':
      'Saved Discord target · '+poll+'. Monitor local AI · '+ai+'.'
    if(summary.textContent!==text)summary.textContent=text
    const readings=body.querySelector('.gs-monitor-readings')
    const availability=lan.ending||!lan.state||owner&&!host?'Reading availability is unconfirmed. Wait for current server status.':
      lan.state.metrics?'Host and assigned server readings are available.':'Only assigned server readings are available.'
    if(readings.textContent!==availability)readings.textContent=availability
  }
  function monitoring(){
    const section=card('Monitoring','Performance')
    if(lan){
      node(section,'p','gs-monitor-host')
      node(section,'p','gs-hint','Change monitoring preferences on the server PC. '+(window.eccFieldHelp?.get('PollIntervalSeconds')?.purpose||''))
      node(section,'p','gs-hint gs-monitor-readings')
      hostChanged()
      return
    }
    field(section,'PollIntervalSeconds','Check Discord for new messages every','Target per channel.',{unit:'seconds',min:1,max:2147483647})
    field(section,'DesktopAiMonitoring','Monitor local AI','Include supported local model activity in Performance.')
    card('Where to make other changes','settings','Use Discord for Bot Settings and Manage Replies. Connect providers in AI Agents. Check CPU temperature and driver setup in Performance → Host → Sensors.')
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
  // The preference can be on before a single write succeeds. The host marks
  // samples Recording only after a flush, while its last write is still fresh.
  function recordingState(r){
    if(typeof r?.enabled!=='boolean')return 'Unavailable'
    if(r.state==='Stopping')return 'Stopping'
    if(!r.enabled)return 'Off'
    if(['Blocked','Failed','Retrying'].includes(r.state))return r.state
    if(r.outcome==='Delayed')return 'Delayed'
    if(r.state==='Active'&&r.outcome==='Recording'&&r.written>0&&Number.isFinite(Date.parse(r.lastWriteUtc)))return 'Recording'
    return r.state==='Pending'?'Pending':'Waiting for a write'
  }
  const recViews=new WeakMap()
  let diagnosticBusy=false
  function recText(el,text){if(el.textContent!==text)el.textContent=text}
  function recSize(n){
    if(!Number.isFinite(n)||n<0)return 'Unknown'
    if(!n||n<1048576)return n.toLocaleString()+' bytes'
    return n%1073741824===0?n/1073741824+' GiB':mib(n)
  }
  function recordingPanel(){
    const panel=node(body,'article','gs-card gs-rec-summary')
    panel.id='recording-health'
    const metrics=node(panel,'div','gs-rec-metrics')
    function metric(label,cls){
      const group=node(metrics,'div',cls)
      group.setAttribute('role','group')
      group.setAttribute('aria-label',label)
      const value=node(group,'strong')
      node(group,'span','gs-rec-label',label)
      return {group,value,info:node(group,'span')}
    }
    const state=metric('REC now','gs-rec-current'),last=metric('Last successful write','gs-rec-last')
    state.value.className='gs-rec-state'
    state.value.setAttribute('role','status')
    const space=metric('Storage in use','gs-rec-storage')
    const bar=node(space.group,'progress')
    bar.setAttribute('aria-label','Storage used against the active recording limit')
    const preference=node(panel,'p','gs-hint')
    const alert=node(panel,'p','gs-rec-alert')
    alert.setAttribute('role','status')
    const view={panel,state,last,space,bar,preference,alert}
    if(nativeProfiles&&!lan){
      const details=node(panel,'details','gs-rec-details')
      node(details,'summary','','Paths, retention and technical details')
      node(details,'p','gs-hint','Logs/Desktop/Recordings holds active segments. Full budgets move to Logs/Desktop/RecordingArchive outside the limit. Review history lets you archive or permanently delete inactive logs, transcripts and recordings. Keep private files in Exports secure. Classic REC archives are separate.')
      view.technical=node(details,'p','gs-hint')
      view.journal=node(details,'p','gs-hint')
      view.journal.id='journal-health'
    }
    recViews.set(panel,view)
    return view
  }
  function showRecording(v,r,preference,w){
    const preview=!nativeProfiles&&!lan
    const state=preview?'Preview':recordingState(r),recording=state==='Recording',off=state==='Off'
    const problem=['Blocked','Failed','Retrying'].includes(state)
    recText(v.state.value,state)
    if(v.state.value.dataset.active!==String(recording))v.state.value.dataset.active=String(recording)
    const data=recording?'Performance and events':off?'No active capture':preview?'No host writes':'Writes unconfirmed'
    recText(v.state.info,data)
    const time=Date.parse(r?.lastWriteUtc)
    recText(v.last.value,Number.isFinite(time)?new Date(time).toLocaleTimeString():r?'No write yet':'Unknown')
    recText(v.last.info,Number.isFinite(time)?(off?'Previous session · ':'')+new Date(time).toLocaleDateString():'')
    // Off and Pending report the next limit, not a live budget.
    const active=!off&&r?.state!=='Pending'&&Number.isFinite(r?.budgetBytes)&&r.budgetBytes>0&&Number.isFinite(r.retainedBytes)&&r.retainedBytes>=0
    recText(v.space.value,recSize(r?.retainedBytes)+(active?' of '+recSize(r.budgetBytes):''))
    recText(v.space.info,active?'Active limit':r?'Retained · No active limit':'')
    if(v.bar.hidden!==!active)v.bar.hidden=!active
    if(active){
      if(v.bar.max!==r.budgetBytes)v.bar.max=r.budgetBytes
      if(v.bar.value!==Math.min(r.budgetBytes,r.retainedBytes))v.bar.value=r.retainedBytes
    }else{
      v.bar.removeAttribute('max')
      v.bar.removeAttribute('value')
    }
    const savedLabel=typeof preference==='boolean'?(preference?'On':'Off'):'Unknown'
    recText(v.preference,preview?'Browser preview only. Preferences expire on reload. Recording stays off.':
      'Saved preference · '+savedLabel+(r?.nextBudgetBytes?' · Next recording limit '+recSize(r.nextBudgetBytes):'')+
      (recording?' · '+(r.categories||[]).join(' / '):''))
    const warnings=[]
    if(state==='Unavailable')warnings.push(lan?'Recording status unavailable. Check the server PC or reconnect.':'Recording status unavailable. Waiting for the next host update.')
    if(problem)warnings.push((r.message||'Check free space and recording permissions on the server PC.')+(lan?' Retry on the server PC.':' Then use Retry recording.'))
    if(state==='Delayed'||state==='Waiting for a write')warnings.push('No recent write confirmed. Check the server PC for storage or sampling problems.')
    if(off&&preference===true)warnings.push('Recording is saved as on but the host is off. Check the Journal before retrying.')
    if(off&&['Failed','Interrupted'].includes(r.outcome))warnings.push('Previous session '+r.outcome.toLowerCase()+'. Check the Journal and storage before restarting.')
    if(off&&r.message?.includes('history'))warnings.push(r.message+' Check storage access.')
    if(r?.dropped>0||w?.skipped>0)warnings.push('Host session · '+(r?.dropped??0)+' dropped records'+(w?' · '+w.skipped+' skipped events':'')+'. Check disk speed and available space.')
    if(w===null||['Retrying','Stopped'].includes(w?.state)||w?.droppedErrors>0||w?.dropped>0)
      warnings.push('Journal · '+(w?.state||'Unavailable')+'. Check free space and permissions. Review technical details for lost events.')
    recText(v.alert,warnings.join(' '))
    if(!v.technical)return
    recText(v.technical,r?recordingSummary(r)+' · '+mib(r.retainedBytes)+' retained · Queued '+r.queued+' · Dropped '+r.dropped+' · Retries '+r.retries:'Waiting for host details.')
    recText(v.journal,w?w.state+' · '+w.message+' Pending '+w.pending+' · Storage failures '+w.failures+' · Dropped '+w.dropped+' · Errors lost '+w.droppedErrors+' · REC events skipped '+(w.skipped||0):'Journal health unavailable. Retrying…')
    if(v.controls){
      const ready=off&&preference===false
      for(const button of v.controls){
        const retry=button.dataset.diag==='RetryRecording',disabled=diagnosticBusy||(!ready&&!retry)
        if(button.disabled!==disabled)button.disabled=disabled
        if(retry&&button.hidden!==!warnings.length)button.hidden=!warnings.length
      }
      recText(v.lock,ready?'Exports are saved locally. Review reports before sharing.':'Stop REC, save settings and wait for Off before replay, archive or export.')
    }
  }
  function recordingLevels(section){
    node(section,'p','gs-hint gs-rec-levels','DEBUG adds internal decisions. ERROR explains failures. CONTEXT describes what happened and why in plain English. PERF records elapsed time. Switching DEBUG off keeps the other levels.')
  }
  function refreshLanRecording(){
    if(!lan||current!=='logging')return
    const v=recViews.get(document.getElementById('recording-health'))
    if(!v)return
    const owner=!lan.ending&&lan.state?.role==='Owner'&&lan.state.canHost
    const host=owner?lan.state.hostSettings:null
    showRecording(v,host?.recording,host?.recordingPreference)
    if(v.panel.hidden===!!owner)v.panel.hidden=!owner
    if(v.levels.hidden===!!owner)v.levels.hidden=!owner
    if(owner&&lan.state.canJournal&&lan.readJournal){
      if(!v.open)v.open=action(v.access.parentElement,'Open Journal','file',openJournal,'gs-link')
    }else if(v.open){v.open.remove();v.open=null}
    recText(v.access,owner?'Read only. Change recording, review history and export files on the server PC.':'Recording status and diagnostic files are restricted. Contact an Owner or use the server PC.')
    recText(v.debug,typeof host?.debug==='boolean'?'Saved debug logging · '+(host.debug?'On':'Off'):'Debug logging status unavailable.')
  }
  function paintHealth(){
    const w=latestWriter,r=latestRecording,state=recordingState(r)
    const alert=['Failed','Blocked','Retrying','Delayed','Waiting for a write','Unavailable'].includes(state)||r?.dropped>0||w?.skipped>0
    if(recStatus){
      recText(recStatus,'REC · '+state+(state==='Recording'?' · Active':'')+(r?.dropped>0?' · '+r.dropped+' dropped':''))
      if(recStatus.dataset.active!==String(state==='Recording'))recStatus.dataset.active=String(state==='Recording')
      recStatus.classList.toggle('diag-alert',alert)
    }
    const v=recViews.get(document.getElementById('recording-health'))
    if(v)showRecording(v,r,saved?.DesktopRecording,w)
  }
  // A request goes directly to the diagnostic snapshot, never into the game worker queue.
  function openJournal(request=''){
    if(typeof request!=='string')request=''
    const exact=/^(.+) · request (\d+)$/.exec(request)
    const linkedEvent=r=>lan?r.detail.startsWith(request+' · '):r.area===request
    const linkedGroup=r=>exact?r.area===exact[1]&&r.timeline?.some(c=>
      c.request===Number(exact[2])||c.earlierRequests?.includes(Number(exact[2]))):r.area===request
    const account=lan?.state?.username,device=lan?.state?.workspaceDevice
    const allowed=()=>!lan||!!(lan.readJournal&&!lan.ending&&lan.state?.canJournal&&lan.state.role==='Owner'&&
      lan.state.username===account&&lan.state.workspaceDevice===device)
    if(!allowed()||document.querySelector('.ecc-journal[open]'))return
    const modal=node(document.body,'dialog','ecc-journal')
    modal.setAttribute('aria-labelledby','ecc-journal-title')
    const top=node(modal,'div','ej-tools')
    const heading=node(top,'h2','','Notification Center & Journal')
    heading.id='ecc-journal-title'
    glyph(heading,'file')
    const reload=action(top,'Refresh','refresh',()=>read())
    const save=action(top,'Export summary',null,()=>read(null,true))
    save.disabled=true
    action(top,'Close',null,()=>modal.close())
    const modes=node(modal,'div','ej-tools')
    const tabs=['Notifications','Activity','History'].map((title,i)=>action(modes,title,null,()=>{
      mode=i;page=0;render()
    }))
    const badge=node(tabs[0],'b','ej-badge')
    badge.setAttribute('aria-hidden','true')
    const status=node(modal,'div','ej-status')
    status.setAttribute('role','status')
    const controls=node(modal,'div','ej-tools ej-filters')
    const search=node(controls,'input')
    search.type='search'
    search.value=request
    search.placeholder='Find a server, operation or message…'
    search.setAttribute('aria-label','Search Journal')
    function select(title,options){
      const control=node(controls,'select')
      control.setAttribute('aria-label',title)
      for(const option of options)node(control,'option','',option)
      return control
    }
    const kinds={action:'Action needed',restriction:'Restriction',missing:'Missing data',complete:'Completed'}
    const state=select('Incident status',['All notifications','Unread','Open','New','Acknowledged','Resolved'])
    const filter=select('Journal level',['All levels','ERROR','WARN','CONTEXT','DEBUG','PERF'])
    const kind=select('Category',['All categories',...Object.values(kinds)])
    const server=select('Affected server',['All servers'])
    const rows=node(modal,'div','ej-list')
    rows.tabIndex=0
    const foot=node(modal,'div','ej-tools')
    const count=node(foot,'span')
    const prev=action(foot,'Newer',null,()=>{page--;render()})
    const next=action(foot,'Older',null,()=>{page++;render()})
    node(modal,'small','','Export summary saves counts and times for all groups. Names, messages and paths stay private.')
    let events=[],incidents=[],page=0,mode=request?1:0,stale=true
    function active(){
      if(!modal.open)return false
      if(allowed())return true
      modal.close()
      modal.remove()
      window.eccJournalBadge(0)
      return false
    }
    // Resolve current profiles on every visit. Stored rows never supply a URL or command.
    function destination(r){
      const area=r.area.replace(/\[[^\]]+\]$/,'')
      const matches=p=>p.prefix.toUpperCase()===r.profile.toUpperCase()
      const p=r.profile&&profiles.find(matches)
      if(r.profile&&(!p||lan&&!lan.state.servers?.some(matches)))return ['Activity']
      if(/discord|^Browser tools · integration reply-/i.test(area))return ['Discord',showDiscord]
      if(/performance|sensor|resource|disk|memory/i.test(area))return ['Performance',()=>showPerformance(p?.prefix),p]
      if(/ECC Updates|storage|Browser update/i.test(area))return !lan||lan.state.canHost?['Updates',()=>mount(settingsPage,'updates')]:['Activity']
      if(/operations|schedule|backup/i.test(area))return ['Operations',showOperations]
      if(/AI metrics|AI agents|^Browser tools · integration provider-save/i.test(area))return ['AI Agents',showAgents]
      if(/recording|journal summary|diagnostics/i.test(area))return lan?['Activity']:['Logging',()=>mount(settingsPage,'logging')]
      if(p){
        if(!lan&&!r.resolved&&area.startsWith('Server Control · Login ')&&p.id==='hy'&&p.online&&!serverLocked(p)&&
           !p.login?.joinable&&['Pending','Expired','Failed'].includes(p.login?.state))
          return ['Server Login',()=>{switchDesktop(p);bringTool('Server Control');serverLogin(p)},p]
        const apps=Object.keys(desktopTools(p))
        const mod=/^Browser tools · mods |^Game tools · (LocalMods |(Spt|Pz)?Mod |Hytale (Add|Delete|Toggle|Notes|Link|UpdateMod|CheckMods|Configs|ModFolder|OpenSelected|Search|MoreMods|ModPage)\b)/i.test(area)
        const name=mod?apps.find(n=>/mods|workshop/i.test(n))||'Server Manager':
          /config/i.test(area)?'Config Editor':
          /profile editor|^Profiles · Update\b|^Browser tools · manage (profile|update)\b/i.test(area)?'Profile Editor':
          /^Profiles · (Launcher|Credentials)\b|^Browser tools · launcher /i.test(area)?'Server Manager':
          /^Game tools · Hytale |^Browser tools · game hytale /i.test(area)&&apps.includes('Hytale Manager')?'Hytale Manager':
          /^Game tools · /i.test(area)?'Server Manager':'Server Control'
        return [name,()=>{switchDesktop(p);bringTool(name)},p]
      }
      if(/profile|config|server|game tools/i.test(area))return ['Profiles',showProfiles]
      if(/settings/i.test(area))return ['Settings',()=>mount(settingsPage)]
      return ['Activity']
    }
    const stamp=time=>new Date(time).toLocaleString()
    function timeline(body,r){
      const details=node(body,'details')
      details.open=mode===2
      node(details,'summary','','Timeline')
      const changes={acknowledge:'Acknowledged',resolve:'Resolved',reopen:'Reopened',cleared:'Cleared by worker'}
      const items=(r.history||[]).map(h=>[h.time,changes[h.action]])
      for(const cause of r.timeline||[]){
        if(cause.firstTime<cause.time)items.push([cause.firstTime,cause.detail])
        const earlier=cause.earlierRequests?.length?' · Earlier requests · '+cause.earlierRequests.join(', '):''
        items.push([cause.time,(cause.request?'Request '+cause.request+' · ':'')+cause.detail+earlier])
      }
      node(details,'small','','First occurrence · '+stamp(r.firstTime)+' · Latest · '+stamp(r.time))
      for(const [time,text] of items.sort((a,b)=>a[0]-b[0]))
        node(details,'div','ej-transition',stamp(time)+' · '+text)
      node(details,'small','','Up to 8 distinct causes and 8 status changes per group.')
    }
    function incidentRow(row,r){
      row.classList.add('ej-incident')
      row.dataset.unread=!!r.unread
      row.dataset.id=r.id
      const body=node(row,'div')
      node(body,'strong','',r.area+(r.count>1?' · ×'+r.count:''))
      const label=r.kind==='complete'?'Completed':r.resolved?'Resolved':r.acknowledged?'Acknowledged':'Open'
      node(body,'small','ej-meta',(r.unread?'Unread':'Read')+' · '+(r.kind==='complete'?'':kinds[r.kind]+' · ')+label)
      node(body,'div','',r.detail)
      timeline(body,r)
      const links=node(body,'div','ej-tools')
      const [title,go,target]=destination(r)
      action(links,title,null,()=>{
        if(!active())return
        if(!go){mode=1;page=0;filter.selectedIndex=0;search.value=r.area;render();return}
        modal.close()
        leave(()=>{
          if(!allowed())return
          const [name,visit,current]=destination(r)
          if(name===title&&target===current)visit?.()
          else showProfiles()
        })
      })
      const commands=r.unread?['read']:[]
      if(r.level!=='CONTEXT')commands.push(...(r.resolved?['reopen']:r.acknowledged?['resolve']:['acknowledge','resolve']))
      for(const op of commands)
        action(links,{read:'Mark read',resolve:'Resolve',reopen:'Reopen',acknowledge:'Acknowledge'}[op],null,
          ()=>read({id:r.id,action:op,revision:r.revision}),'ej-command').disabled=stale||reload.disabled
    }
    function render(preserve=false){
      if(!active())return
      const offset=preserve?rows.scrollTop:0
      const focusId=preserve&&rows.contains(document.activeElement)&&document.activeElement.closest('.ej-row')?.dataset.id
      const expanded=preserve?new Set([...rows.querySelectorAll('details[open]')].map(el=>el.closest('.ej-row').dataset.id)):null
      tabs.forEach((b,i)=>{b.setAttribute('aria-pressed',String(mode===i));b.classList.toggle('primary',mode===i)})
      // Keep the level selector first when only Activity is available.
      if(mode!==0)state.remove()
      else if(!state.isConnected)filter.before(state)
      kind.hidden=server.hidden=mode===1
      rows.setAttribute('aria-label',tabs[mode].firstChild.textContent)
      const q=search.value.trim().toLowerCase()
      const matches=(mode===1?events:incidents).filter(r=>
        (!request||search.value!==request||(mode===1?linkedEvent(r):linkedGroup(r)))&&
        (!filter.selectedIndex||filter.value===r.level)&&
        (mode===1||(!kind.selectedIndex||kind.value===kinds[r.kind])&&(!server.selectedIndex||server.value===r.profile)&&
          (mode===2?r.resolved||r.history?.length:[true,r.unread,!r.resolved,!r.acknowledged&&!r.resolved,r.acknowledged&&!r.resolved,r.resolved][state.selectedIndex]))&&
        (!q||search.value===request||(r.area+' '+r.detail+' '+(r.profile||'')).toLowerCase().includes(q)||r.timeline?.some(c=>c.detail.toLowerCase().includes(q))))
      page=Math.max(0,Math.min(page,Math.ceil(matches.length/40)-1))
      const start=page*40,batch=matches.slice(start,start+40)
      const fragment=document.createDocumentFragment()
      for(const r of batch){
        const row=node(fragment,'div','ej-row')
        row.dataset.level=r.level
        const time=node(row,'time','',new Date(r.time).toTimeString().slice(0,8))
        time.dataset.tip=stamp(r.time)
        node(row,'b','',mode!==1&&r.level==='CONTEXT'?'Done':r.level)
        if(mode!==1){
          incidentRow(row,r)
          if(expanded)row.querySelector('details').open=expanded.has(row.dataset.id)
        }else{
          const body=node(row,'div')
          node(body,'strong','',r.area)
          node(body,'div','',r.detail+(Number.isFinite(r.ms)?' · '+r.ms+' ms':''))
        }
      }
      if(!batch.length)node(fragment,'p','',request&&search.value===request&&mode===1?
        'This request is outside the available activity. Check Logs/Desktop on the host for the request number.':
        q?'No matches.':mode===0?'No notifications in this view.':mode===2?'No changes or completed operations yet.':'No recent events.')
      rows.replaceChildren(fragment)
      rows.scrollTop=offset
      // Never move focus to a different incident's command when the original
      // command disappears, including under the unread and open filters.
      if(focusId){
        const summary=[...rows.children].find(item=>item.dataset.id===focusId)?.querySelector('summary')
        ;(summary||rows).focus({preventScroll:true})
      }
      count.textContent=matches.length?(start+1)+'–'+(start+batch.length)+' of '+matches.length:'0 entries'
      prev.disabled=page===0
      next.disabled=start+batch.length>=matches.length
    }
    async function read(change,exporting=false){
      if(!active()||reload.disabled||stale&&(change||exporting))return
      if(!lan&&!window.diagnosticsRequest){
        status.textContent='Open ECC Desktop to read the local Journal. Browser previews have no journal access.'
        reload.disabled=true
        return
      }
      reload.disabled=save.disabled=true
      status.textContent=exporting?'Preparing summary…':change?'Updating notification…':'Reading Journal…'
      const nativeExport=exporting&&!lan&&window.chrome?.webview
      try{
        if(exporting&&!nativeExport){
          status.textContent='Use ECC Desktop to save a Journal summary in ECC Exports.'
          return
        }
        if(nativeExport){
          const result=await window.diagnosticsRequest('JournalExport')
          if(active())status.textContent=result.message
          return
        }
        const data=lan?await lan.readJournal(change):change?await window.diagnosticsRequest('Incident',change):await window.diagnosticsRequest('Journal')
        if(!active())return
        if(!Array.isArray(data.events))throw Error()
        events=lan?data.events.map(r=>({time:r.stamp,level:r.level,area:'Program',detail:r.text})).reverse():data.events.slice().reverse()
        if(!Array.isArray(data.incidents)){
          incidents=[]
          mode=1
          stale=true
          tabs[0].hidden=tabs[2].hidden=true
          status.textContent='This host provides recent activity only.'
          return
        }
        tabs[0].hidden=tabs[2].hidden=false
        // REC-off failures can be grouped without a separate visible activity
        // row. Match the recorded cause, never another operation's numeric ID.
        if(stale&&request&&search.value===request&&!events.some(linkedEvent)&&data.incidents.some(linkedGroup))mode=0
        incidents=data.incidents
        const selected=server.value
        server.length=1
        for(const name of [...new Set(incidents.map(r=>r.profile).filter(Boolean))].sort())
          node(server,'option','',name).selected=name===selected
        stale=false
        badge.textContent=data.unread
        window.eccJournalBadge(data.unread)
        const writer=data.writer
        status.textContent=data.unread+' unread for you · Incident changes are shared with Owners.'+
          (writer?' '+writer.message+' · '+writer.pending+' pending · '+writer.dropped+' dropped.':'')+
          (['Retrying','Unavailable','Stopped'].includes(writer?.notificationState||data.notificationState)?' Journal changes may only last this session. Check Logs/Desktop.':'')

      }catch{
        if(!active())return
        stale=true
        status.textContent=(exporting?'Could not confirm export.':change?'Change unconfirmed. The entry may have changed.':'Could not refresh the Journal.')+
          ' Previous results may be stale. Refresh before trying again.'
      }finally{
        reload.disabled=false
        save.disabled=stale
        if(active()&&(!nativeExport||stale))render(true)
      }
    }
    search.oninput=filter.onchange=state.onchange=kind.onchange=server.onchange=()=>{page=0;render()}
    modal.onclose=()=>modal.remove()
    modal.showModal()
    search.focus()
    read()
  }
  document.getElementById('openJournal').onclick=()=>openJournal()
  window.eccJournalBadge=total=>{
    const button=document.getElementById('openJournal')
    const count=Number.isSafeInteger(total)&&total>0?String(total):''
    if(button.dataset.unread===count)return
    button.dataset.unread=count
    const label='Open Notification Center and Journal'+(count?' · '+count+' unread':'')
    button.setAttribute('aria-label',label)
    button.dataset.tip=label
    const badge=button.querySelector('.ej-badge')||node(button,'b','ej-badge')
    badge.textContent=count
    badge.hidden=!count
  }
  // Browser permissions arrive after script initialization and can change mid-session.
  // Check again on every open, even if the row was drawn before a revocation.
  window.eccOpenRequestJournal=openJournal
  async function health(){
    if(checking||!window.diagnosticsRequest)return
    checking=true
    const before=latestRecording
    try{
      const {writer,events,updateBadge,recording,journalUnread}=await window.diagnosticsRequest('Health',{after})
      window.eccJournalBadge?.(journalUnread)
      if(updateBadge&&badge.textContent!==updateBadge)badge.textContent=updateBadge
      latestWriter=writer??null
      // A performance sample can arrive while the health request is in flight.
      if(before===latestRecording)latestRecording=recording
      if(latestRecording){
        // Live samples omit history. Preserve the health snapshot's history for Operations.
        const snapshot=latestRecording===recording?recording:{...latestRecording,history:recording?.history}
        window.eccOperations?.recording?.(snapshot,recordingSummary)
        if(recStatus)recStatus.dataset.tip=recordingSummary(latestRecording)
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
    }catch{
      latestWriter=null
      if(before===latestRecording)latestRecording=null
      if(!latestRecording&&recStatus)recStatus.dataset.tip='Recording status unavailable. Waiting for a host update.'
      paintHealth()
    }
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
  function diagnostics(section,view){
    action(section,'Desktop Journal','file',openJournal,'gs-link')
    view.lock=node(section,'p','gs-hint')
    const groups=node(section,'div','gs-rec-groups')
    const history=node(groups,'div','diag-actions')
    const exports=node(groups,'div','diag-actions')
    node(section,'p','gs-hint','Close Classic and stop Desktop recording before reviewing Classic files. Review history still covers Desktop files only.')
    const removalNote=node(section,'p','gs-hint')
    const hint=node(section,'p','gs-hint gs-rec-result')
    const replay=node(section,'div','')
    const cancel=action(section,'Cancel export',null,async()=>{
      const current=job
      if(!current||cancel.disabled)return
      cancel.disabled=true
      hint.textContent='Cancelling '+current.action+'…'
      try{
        const response=await window.diagnosticsRequest('CancelJob',{job:current.id})
        if(job===current&&response.ok===false)hint.textContent='The job may have finished. Waiting for the final result…'
      }catch(e){
        if(job===current){hint.textContent=e.message;cancel.disabled=false}
      }
    },'gs-rec-cancel')
    cancel.hidden=true
    let job
    hint.setAttribute('role','status')
    async function request(op,payload={}){
      const reviewing=op==='HistoryPreview'||op==='HistoryClassicPreview',removing=op==='HistoryDelete'
      const archiving=op==='HistoryArchive'||op==='HistoryArchiveCopy'
      const isHistory=reviewing||removing||archiving
      if(!isHistory&&op!=='Private'&&op!=='Sanitized')return window.diagnosticsRequest(op,payload)
      const current=job={id:crypto.randomUUID(),action:reviewing?'review':removing?'removal':archiving?'archive':'export'}
      cancel.textContent='Cancel '+current.action
      cancel.hidden=cancel.disabled=false
      hint.textContent='Working in the background…'
      try{
        return await window.diagnosticsRequest(op,{...payload,job:current.id},({stage,done,total,bytes})=>{
          if(job!==current||cancel.disabled)return
          if(!isHistory){
            hint.textContent=done+' of '+total+' segments processed · '+mib(bytes)+' read'+(done===total?' · Finishing…':'')
            return
          }
          if(stage==='Removing originals'){
            current.action='removal'
            cancel.textContent='Cancel removal'
          }
          hint.replaceChildren()
          node(hint,'strong','',stage)
          hint.append(' · '+done+(total?' of '+total:'')+((total||done)===1?' file':' files')+' checked · '+mib(bytes)+' read')
        })
      }finally{
        if(job===current){job=null;cancel.hidden=true}
      }
    }
    function historySkipped(result,classic){
      const lines=[]
      for(const item of result.skippedItems||[]){
        // Mirror the reviewed scope's history formats. Unrelated files count
        // toward the skipped total but their names stay out of the review.
        if(typeof item.entry!=='string')continue
        const owned=classic?(
          /^Classic\/(?:program|bot)_\d{8}(?:_\d{6})?\.log$/.test(item.entry)||
          /^Classic\/(?:console|crash-breadcrumbs)\.log$/.test(item.entry)||
          /^Classic\/console_\d{8}_\d{6}_(?:startup(?:_\d{3})?|[a-f0-9]{32})\.log$/.test(item.entry)||
          /^Classic\/Diagnostics\/ecc-diagnostics-\d{8}-\d{6}-[1-9]\d*-[a-f0-9]{6}-\d{3}\.jsonl$/.test(item.entry)
        ):(
          /^Desktop-\d{8}-\d{9}-\d+-\d{3,}\.log$/.test(item.entry)||
          /^(?:Recordings|RecordingArchive)\/Performance-\d{8}-\d{9}-[a-f0-9]{32}\.jsonl$/.test(item.entry)||
          /^Transcripts\/console_\d{8}_\d{6}_[a-fA-F0-9]{32}\.log$/.test(item.entry)
        )
        if(!owned)continue
        const reason=typeof item.reason==='string'&&!/[\\/\r\n]/.test(item.reason)?item.reason:'Retained'
        lines.push(item.entry+' · '+reason)
      }
      return lines
    }
    async function run(op){
      if(diagnosticBusy)return
      diagnosticBusy=true
      for(const b of view.controls)b.disabled=true
      try{
        if(op==='Private'||op==='Sanitized'){
          const privateCopy=op==='Private'
          const choice=await window.eccPatch.ask({title:privateCopy?'Create a private archive?':'Create a sanitized summary?',
            message:privateCopy?'Private files may contain server details and sensitive text. Keep this ZIP on a trusted device.':'Save an aggregate report locally. Review it before sharing.',
            choices:[{label:'Cancel',value:'cancel'},{label:'Create',value:'yes',danger:privateCopy}]})
          if(choice!=='yes')return
        }
        hint.textContent='Working in the background…'
        let result=await request(op)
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
        const classic=op==='HistoryClassicPreview',review=classic||op==='HistoryPreview'
        if(review&&result.ok&&result.files>0){
          if(typeof result.ticket!=='string'||!result.ticket){hint.textContent='The history review is incomplete. Preview again.';return}
          const count=(n,label)=>n+' '+label+(n===1?'':'s')
          const size=count(result.files,classic?'inactive Classic file':'inactive file')+' · '+mib(result.bytes)
          const lines=historySkipped(result,classic)
          const skipped=result.skipped?' Skipped '+count(result.skipped,'file')+'.':''
          const more=result.more?' Review again after this batch for '+count(result.more,'additional candidate')+'.':''
          const protectedFiles=classic?'Active files, reports, Classic REC archives and existing exports stay in place.':'Active files, reports and existing exports stay in place.'
          const location=classic?'Classic/ means Logs/ in this ECC folder. Classic/Diagnostics/ means Logs/Diagnostics/.':'Files are listed relative to Logs/Desktop/ in this ECC folder.'
          const choice=await window.eccPatch.ask({title:classic?'Review Classic history':'Review inactive history',
            message:size+'. '+location+skipped+more+' Archive saves a private ZIP in Exports and keeps the originals. Archive & remove verifies the ZIP before removing originals. Delete permanently creates no archive. '+protectedFiles,
            items:lines.length?[...result.items,'','Skipped ECC files',...lines]:result.items,choices:[{label:'Cancel',value:'cancel'},{label:'Archive',value:'copy'},
              {label:'Archive & remove',value:'move',danger:true},{label:'Delete permanently',value:'delete',danger:true}]})
          let operation
          if(choice==='copy')operation='HistoryArchiveCopy'
          if(choice==='move')operation='HistoryArchive'
          if(choice==='delete'&&await window.eccPatch.ask({title:'Delete without an archive?',
            message:'Delete '+size+'? ECC will not make a ZIP. This cannot be undone.',
            choices:[{label:'Cancel',value:'cancel'},{label:'Delete permanently',value:'confirm-delete',danger:true}]})==='confirm-delete')
            operation='HistoryDelete'
          if(operation==='HistoryDelete'||operation==='HistoryArchive'){
            removalNote.textContent=(classic?'Classic · Logs/ · ':'Logs/Desktop/ · ')+size+'. Existing exports and game files stay in place. Cancelling removal stops the remaining work. Files already deleted cannot be restored by cancelling.'
          }
          result=await request(operation||'HistoryCancel',{ticket:result.ticket})
          if(!operation&&result.ok){hint.textContent='History unchanged.';return}
        }
        if(op==='Preview'&&result.ok&&result.files>0){
          const choice=await window.eccPatch.ask({title:'Clean up incomplete exports?',message:result.files+' abandoned staging files · '+mib(result.bytes)+'. Completed exports, logs and recordings will be retained.',
            choices:[{label:'Cancel',value:'cancel'},{label:'Remove files',value:'yes',danger:true}]})
          if(choice!=='yes'){hint.textContent='Cleanup cancelled.';return}
          result=await window.diagnosticsRequest('Cleanup',{ticket:result.ticket})
        }
        hint.textContent=result.message+(result.path?' · '+result.path:'')
        if(review){
          const lines=historySkipped(result,classic)
          if(lines.length){
            const detail=node(hint,'span','',lines.join('\n'))
            detail.style.cssText='display:block;white-space:pre-wrap;max-height:10rem;overflow:auto;user-select:text'
            detail.tabIndex=0
          }
        }
      }catch(e){hint.textContent=e.message}
      finally{removalNote.textContent='';diagnosticBusy=false;paintHealth()}
    }
    view.controls=[]
    for(const [group,op,label] of [[view.panel,'RetryRecording','Retry recording'],[history,'HistoryPreview','Review history'],[history,'HistoryClassicPreview','Review Classic history'],[history,'Replay','Replay recent samples'],
      [exports,'Sanitized','Sanitized report'],[exports,'Private','Private ZIP'],[exports,'Preview','Clean failed exports']]){
      const button=action(group,label,null,()=>run(op))
      button.dataset.diag=op
      view.controls.push(button)
    }
    paintHealth()
    health()
  }
  function verify(section){
    const b=action(section,'Verify required files','check',async()=>{
      if(b.disabled)return
      const start=performance.now()
      const show=(state,reason,journal)=>{
        if(!window.eccFeedback){info.textContent=reason;return}
        window.eccFeedback(info,{state,title:'Verify required files',reason,started:start,journal})
      }
      b.disabled=true
      show('pending','Checking the installed portable runtimes against the local inventory.')
      log('DEBUG','Started a portable package verification.')
      try{
        const message=await window.eccVerifyFiles()
        const missing=/missing or empty/i.test(message)
        show(missing?'failed':nativeProfiles?'complete':'interrupted',message,missing?'Prerequisites':undefined)
        log('CONTEXT','Portable verification returned a result.')
      }catch(error){
        show(error.interrupted?'interrupted':'failed','Verification failed. Check the package and folder permissions.',error.journal)
        log('ERROR','Could not verify the portable package.')
      }finally{
        b.disabled=false
        log('PERF','Portable verification returned',performance.now()-start)
      }
    },'gs-link')
    const info=node(section,'div','gs-hint')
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
    if(accessLocked())return
    if(!accessChanged())accessDraft=null
    current=page
    for(const b of root.querySelectorAll('.gs-menu button'))b.setAttribute('aria-pressed',String(page===b.dataset.page))
    body.replaceChildren()
    body.scrollTop=0
    const [heading,symbol]=pages[page]
    glyph(node(body,'h2','gs-heading',heading),symbol)
    if(page==='browser'&&(!lan||lan.state?.canHost&&lan.state.role==='Owner')){
      if(accessDraft){body.append(accessDraft.panel);return}
      monitorAccess(node(body,'div'))
    }
    let section
    if(page==='performance'){
      monitoring()
      log('CONTEXT','Opened monitoring preferences for Discord and local AI.')
      return
    }
    if(lan&&!['general','appearance','about'].includes(page)){
      if(page==='logging'){
        const view=recordingPanel()
        view.levels=card('Diagnostic detail','terminal')
        view.debug=node(view.levels,'p','gs-hint')
        recordingLevels(view.levels)
        section=card('Journal, history and exports','file')
        view.access=node(section,'p','gs-hint')
        refreshLanRecording()
        return
      }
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
      if(page==='automation')link(section,'Operations','Operations',showOperations)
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
        field(section,'Theme','Color theme',lan?'Save for this account.':nativeProfiles?'Preview instantly. Save for this Windows account.':'Preview instantly. Save until you reload or close this page.',{options:palettes})
        if(lan)field(section,'Compact','Compact server rows','Save the layout preference for your account.')
        else field(section,'DesktopReduceMotion','Reduce motion','Limit animations and transitions.')
        const motion=node(section,'div','gs-row')
        const preview=action(motion,'Preview navigation motion',null,()=>{
          window.eccNavigation?.toggle()
          preview.setAttribute('aria-pressed',String(!!window.eccNavigation?.enabled))
        })
        preview.setAttribute('aria-pressed',String(!!window.eccNavigation?.enabled))
        preview.disabled=!window.eccNavigation
        if(!window.eccFieldHelp?.(preview,'NavigationMotion',{host:motion,disabled:preview.disabled?'Navigation preview is unavailable in this view.':''}))
          node(motion,'small','gs-hint','This session only. Reduce motion takes priority.')
        const panel=node(body,'div')
        panel.id='personalize'
        window.eccLayout.personalize(panel)
        break
      }
      case 'downloads':
      case 'disabledMods': {
        const mods=page==='disabledMods'
        const key=mods?'DesktopDisabledFolder':'DesktopDownloadFolder'
        const pick=mods?'PickDisabledMods':'PickDownloads',open=mods?'OpenDisabledMods':'OpenDownloads'
        section=card(mods?'Disabled mods on another drive':'Mod and game server downloads','folder')
        if(mods)node(section,'p','gs-hint','Choose an empty folder on the game drive outside games, ECC and Downloads. Disable moves the original mod here. Enable returns it.')
        const path=node(section,'output','gs-download-path')
        path.setAttribute('aria-label',mods?'Disabled mod location':'Download location')
        path.textContent=draft[key]||'Default · ECC portable folders'
        const actions=node(section,'div','gs-actions')
        async function request(op){
          const picking=op===pick,before=draft
          actions.inert=true
          try{
            const result=await window.settingsRequest(op)
            if(!actions.isConnected||before!==draft||busy)return
            if(!picking){
              if(!result?.opened)throw Error()
              return notice(mods?'Opened the saved disabled mods folder.':'Opened the saved download folder.','ok')
            }
            if(result?.cancelled)return notice('Folder selection cancelled.')
            if(typeof result?.path!=='string'||!result.path.trim())throw Error()
            change(result.path)
          }catch{
            if(actions.isConnected&&before===draft&&!busy)notice(picking?'Could not choose a local folder. Try again.':mods?'Could not open the saved folder. Reconnect the original drive and check the folder.':'Could not open the saved folder. Check the drive or choose another location.','error')
          }finally{actions.inert=false}
        }
        function change(value){
          draft[key]=value
          render(current)
          refresh()
          notice(value===saved[key]?'Using the saved location.':mods?'Save changes to apply the disabled mods location.':'Save changes to use this location for new downloads.')
        }
        const choose=action(actions,'Choose folder','folder',()=>request(pick),'primary')
        action(actions,'Open folder',null,()=>request(open)).disabled=!saved[key]||saved[key]!==draft[key]
        action(actions,'Use defaults','refresh',()=>change('')).disabled=!draft[key]
        window.eccFieldHelp?.(choose,key,{host:section})
        node(section,'p','gs-hint',mods?'Only original mods and their organizing folders go here. Tracking stays in ECC. No backups. Enable all stored mods before changing this folder.':'Steam and publisher installers keep their own paths. Logs and temporary staging files stay in ECC.')
        card('If the folder becomes unavailable','disk',mods?'Reconnect the original drive and check the folder. ECC stops on conflicts without overwriting mods.':'ECC stops the download. Reconnect the drive or choose another folder before retrying. ECC won’t switch locations automatically.')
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
        window.eccFieldHelp?.(picker,'GameImageProfile',{host:section})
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
      case 'logging':{
        const view=recordingPanel()
        section=card('Recording preferences','chart')
        field(section,'DesktopRecording','Record performance and diagnostics','Save samples and filtered events every two seconds. Turning recording off keeps previous files.')
        field(section,'DesktopMultiDayBudget','Use 4 GiB for the next recording','Off uses 1 GiB. Existing files stay on disk.')
        section=card('Diagnostic detail','terminal')
        field(section,'DebugMode','Debug logging','Use briefly while troubleshooting. Additional detail uses CPU and disk space.')
        recordingLevels(section)
        if(nativeProfiles)diagnostics(card('Journal, history and exports','file','See Program in Live Logs for activity and errors. Only reviewed history cleanup removes archived originals.'),view)
        else showRecording(view)
        break
      }
      case 'updates':
        section=releaseCheck()||card('File verification and repair','folder','Open the desktop app to verify installed runtimes.')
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
    if(busy||accessLocked())return
    // Older category links must use the same draft guard and permission
    // checks as the owning applications in the main sidebar.
    if(page==='discord'||page==='agents'){
      return leave(()=>{
        session++
        if(page==='discord')showDiscord()
        else showAgents()
      })
    }
    if(!Object.hasOwn(pages,page))page='general'
    if(root===container&&(dirty()||accessChanged())){
      showSection(settingsNav,container)
      if(page==='updates'||page==='logging')render(page)
      return
    }
    accessDraft=null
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
      notice(lan?'Save changes applies to your account preferences only.':nativeProfiles?'Global changes apply after saving.':'Preview changes last until you reload or close this page.')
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
    if(!lan?.ending&&pending()){event.preventDefault();event.returnValue=''}
  })
  return {mount,leave,hostChanged,openLogging:()=>mount(settingsPage,'logging'),hasDraft:pending}
})()


;globalThis.eccScriptTrace?.('finish','settings.js');
