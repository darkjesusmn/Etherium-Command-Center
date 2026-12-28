'use strict';
;globalThis.eccScriptTrace?.('start','wizard.js');
(function wizard(){
 const w=document.createElement('dialog')
 w.id='profileWizard'
 w.setAttribute('aria-labelledby','wizardTitle')
 document.body.append(w)
 const steps=['Game & detection','Server details','Launcher','Connections & commands','Automation & safety','Verify & create']
 const games=gameTemplates.concat({id:'custom',prefix:'SRV',name:'Custom server',capacity:16})
 const {protos,priorities,hasSecret}=window.profileOptions
 const defaults=new Map()
 const launchCatalogs=new Map()
 function cacheDefaults(presets){
   launchCatalogs.clear()
   for(const {launchCatalog,...row} of presets){
     defaults.set(row.id,row)
     if(launchCatalog?.length)launchCatalogs.set(row.id,launchCatalog)
   }
 }
 window.launchReference=(id,parent)=>{
   const defs=launchCatalogs.get(id)
   if(!defs)return
   const panel=document.createElement('details')
   panel.className='wide edwide ecc-launch-reference'
   const title=document.createElement('summary')
   title.textContent='Launch argument reference · '+defs.length
   panel.append(title)
   parent.append(panel)
   panel.ontoggle=()=>{
     if(!panel.open||panel.childElementCount>1)return
     const start=performance.now()
     const log=(level,text,ms)=>window.eccDiagnostic?.(level,'Launcher',text,ms)
     log('DEBUG','Reading the bundled game argument reference.')
     try{
       for(const item of defs){
         const line=document.createElement('p'),key=document.createElement('code')
         key.textContent=item.Keys?.join(' ')||item.Key
         if(item.Type==='value')key.textContent+=(item.Style==='equals'?'=':' ')+'<value>'
         line.append(key,' · '+item.Label+(item.Help?' — '+item.Help:''))
         panel.append(line)
       }
       log('CONTEXT','Displayed launch options for review. No profile settings changed.')
     }catch{log('ERROR','Unable to display the argument reference.')}
     finally{log('PERF','Rendered launch argument reference',performance.now()-start)}
   }
 }
 let nextRequest=0
 const pendingChanges=new Set()
 window.eccChangesPending=()=>pendingChanges.size>0
 function request(type,profile,onProgress,files){
   if(window.eccLan)return window.eccLan.request(type,profile)
   const server=type.startsWith('server.')&&type!=='server.planning'
   if(server&&serverLost)return Promise.reject(Object.assign(Error(serverStatusError),{serverLost:true}))
   const game=type==='tools.game'||type==='tools.catalog'&&profile.imageAction==='repair'
   const bridge=window.chrome?.webview
   if(!bridge)throw Error('Desktop profile service unavailable. Restart ECC.')
   const requestId=++nextRequest,start=performance.now()
   const background=type==='server.status'||type==='server.players'||(type==='server.operations'||type==='server.planning')&&profile?.op==='List'||
     type==='settings.request'&&['Health','UpdateStatus'].includes(profile?.op)
   const report=(level,description)=>window.eccDiagnostic?.(level,'Desktop bridge · '+type,
     type+' · request '+requestId+' · '+description,performance.now()-start)
   if(!background)report('DEBUG','Submitting a request to the desktop host.')
   if(['layout.save','profiles.create','profiles.update','profiles.rename','profiles.remove','profiles.restore','profiles.launcher','profiles.credentials','config.save','config.revert','profiles.export','server.send','server.priority','server.fika','server.transport'].includes(type)||
     type==='tools.game'||type==='tools.key'&&profile.action!=='Read'||
     type==='server.planning'&&['Schedule','Cancel','Recover'].includes(profile.op)||
     type==='discord.request'&&profile.op!=='Get'||type==='agent.request'&&['Save','SaveWebsite','PickApp','UnlinkApp','ApproveStop','CheckStop','ApproveUpdate','StopWhenEmpty'].includes(profile.op)||
     type==='settings.request'&&['Save','Private','Sanitized','Cleanup','HistoryArchive','VerifyOffline','SaveUpdatePreferences','CheckRelease','DownloadRelease'].includes(profile.op)||type==='server.operations'&&profile.op!=='List')pendingChanges.add(requestId)
   return new Promise((resolve,reject)=>{
     const done=()=>{
       pendingChanges.delete(requestId)
       bridge.removeEventListener('message',receive)
       clearTimeout(timeout)
     }
     const receive=({data})=>{
       if(data?.requestId!==requestId)return
       if(data.progress){
         // Match the host's Hytale idle deadline, allowing two minutes for cleanup.
         if(type==='tools.game'&&profile.operation==='Hytale'&&(data.progress.stage||data.progress.url)){
           clearTimeout(timeout)
           timeout=setTimeout(expire,40*60*1000)
         }
         onProgress?.(data.progress);return
       }
       done()
       if(server)appendServerLogs(data.logs)
       if(server&&data.serverLost===true)statusFailed(data)
       if(data.error){
         if(!data.serverLost&&type!=='server.status'&&type!=='profiles.join')report(data.reported===true?'DEBUG':'ERROR','The worker rejected this request. Review the related journal entry.')
       }
       else if(!background)report('CONTEXT','The desktop host returned a response to the interface.')
       if(!background||data.error||performance.now()-start>200)report('PERF','Round trip from submission to reply.')
       if(data.error)reject(Object.assign(Error(data.error),{servers:data.servers,serverLost:data.serverLost,reported:data.reported===true||type==='agent.request'&&!data.serverLost}))
       else resolve(data)
     }
     const expire=()=>{
       if(type==='profiles.join'){
         const reason='Join lookup timed out. Retry the read.'
         window.eccDiagnostic?.('ERROR','Profiles · Join for ['+profile.prefix+'] · request '+requestId,reason,performance.now()-start)
         report('PERF','Time waiting for the missing reply.')
         done()
         reject(Error(reason))
         return
       }
       report('CONTEXT','ECC stopped waiting for the desktop reply. The operation may still be running and was not repeated.');report('ERROR','No response before the deadline. Check the current state and matching Journal request before retrying.')
       report('PERF','Time waiting for the missing reply.')
       done()
       reject(type==='agent.request'?Object.assign(Error('AI request timed out. Check the connection.'),{reported:true}):Error(type==='settings.request'?'Settings request timed out. Review diagnostics before retrying.':type.startsWith('tools.')?'Tool timed out. Check the operation before retrying.':server?'Server request timed out. Checking current process status.':type.startsWith('config.')?'Config request timed out. Check the file on disk before retrying.':'Profile service timed out. Reload ECC to check saved profiles before retrying.'))
     }
     let timeout=setTimeout(expire,type==='agent.request'&&profile.op==='ApproveUpdate'||type==='profiles.export'||type==='profiles.browse'||type==='discord.request'&&profile.op==='ExportReplies'||type==='agent.request'&&['PickApp','LaunchApp'].includes(profile.op)||type==='settings.request'&&['Private','Sanitized','HistoryArchive','HistoryPreview','VerifyOffline','InstallUpdate','RollbackUpdate'].includes(profile.op)?3600000:game?40*60*1000:server||type==='agent.request'&&['ApproveStop','CheckStop','ApproveUpdate'].includes(profile.op)?15*60*1000:type==='agent.request'?130000:90000)
     bridge.addEventListener('message',receive)
     try{if(files)bridge.postMessageWithAdditionalObjects({type,requestId,profile},files);else bridge.postMessage({type,requestId,profile})}catch(err){done();report('ERROR','Could not submit to the desktop host.');report('PERF','Time before submission failed.');reject(type==='agent.request'?Object.assign(Error('AI request could not reach the desktop host. Reopen AI Agents.'),{reported:true}):err)}
   })
 }
 if(nativeProfiles){
   window.eccCurseForgeKey=(container,retrySearch)=>{
     const panel=document.createElement('details')
     panel.className='gt-images'
     panel.innerHTML='<summary>CurseForge API key</summary><p class="gt-talk">Optional override for Minecraft and Hytale on this Windows account. If you move ECC to another computer, save the key again or clear the override to use profile or global settings.</p><div class="gt-row"><input type="password" autocomplete="off" maxlength="512" aria-label="CurseForge API key" placeholder="New API key"><button type="button" class="primary">Save key</button><button type="button">Clear override</button></div><output class="gt-status" role="status"></output>'
     const input=panel.querySelector('input'),message=panel.querySelector('output')
     const [save,clear]=panel.querySelectorAll('button')
     const test=document.createElement('button')
     test.type='button'
     test.textContent='Test saved key'
     clear.after(test)
     if(retrySearch){
       const retry=document.createElement('button')
       retry.type='button'
       retry.textContent='Retry search'
       retry.onclick=()=>{if(!save.disabled)retrySearch()}
       test.after(retry)
     }
     const help=document.createElement('p')
     help.className='gt-talk'
     help.textContent='Open https://docs.curseforge.com/rest-api/ and follow the third-party modding service link to apply. Paste your key here, save and test. One override covers Minecraft and Hytale. Installed files remain available offline.'
     input.parentElement.before(help)
     test.onclick=()=>update('Test')
     async function update(action){
       if(save.disabled)return
       const value=action==='Save'?input.value.trim():undefined
       if(action==='Save'&&!value){message.textContent='Enter a key to save.';return}
       if(action!=='Test')input.value=''
       test.disabled=clear.disabled=save.disabled=input.disabled=true
       message.textContent='Checking protected storage…'
       try{
         const result=await request('tools.key',{action,value})
         message.textContent=result.message||(result.configured?'Protected override saved. API access has not been tested.':'No override. ECC will use profile or global settings.')+(retrySearch&&action!=='Read'?' Use Retry search to refresh the catalog.':'')
       }catch(e){message.textContent=e.message}
       finally{test.disabled=clear.disabled=save.disabled=input.disabled=false}
     }
     panel.ontoggle=()=>{if(panel.open)update('Read');else input.value=''}
     save.onclick=()=>update('Save')
     clear.onclick=()=>update('Clear')
     container.append(panel)
   }
   window.browseProfileFolder=async(button,input,showError,ini=false)=>{
     const directory=input.value
     button.disabled=true
     try{
       const result=await request('profiles.browse',{directory,ini})
       if(result.directory&&input.isConnected&&input.value===directory){
         input.value=result.directory
         input.dispatchEvent(new Event('input',{bubbles:true}))
       }
     }catch(err){if(input.isConnected)showError(err.message)}
     finally{button.disabled=false}
   }
   window.insertLaunchPath=async(button,input,folder,showError)=>{
     if(button.disabled||input.disabled)return
     const draft=input.value,start=input.selectionStart,end=input.selectionEnd
     const selected=draft.slice(start,end).trim().replace(/^"(.+)"$/,'$1')
     const directory=/^[a-z]:[\\/]/i.test(selected)?selected:folder
     button.disabled=true
     try{
       const result=await request('profiles.browse',{directory,launchPath:true})
       if(!result.directory||!input.isConnected||input.disabled||input.value!==draft)return
       const before=draft.slice(0,start),after=draft.slice(end)
       const quoted=before.endsWith('"')&&after.startsWith('"')
       const path=result.directory.replace(/\\$/,'\\\\')
       const insert=quoted?path:(/[^\s=:]$/.test(before)?' ':'')+'"'+path+'"'+(/^\S/.test(after)?' ':'')
       input.setRangeText(insert,start,end,'end')
       input.dispatchEvent(new Event('input',{bubbles:true}))
       input.focus()
     }catch(err){if(input.isConnected)showError(err.message)}
     finally{button.disabled=false}
   }
   window.chrome?.webview?.addEventListener('message',({data})=>{
     if(!Array.isArray(data?.recoveries))return
     const due=new Map(data.recoveries.map(r=>[r.prefix,r.due]))
     for(const p of profiles)p.recoveryDue=due.get(p.prefix)
   })
   window.eccLifetimeRequest=async op=>(await request('lifetime.request',{op})).result
   window.diagnosticsRequest=async(op,payload={},progress)=>(await request('settings.request',{...payload,op},progress)).result
   window.settingsRequest=async(op,payload={})=>(await request('settings.request',{...payload,op})).result
   window.eccVerifyFiles=async()=>(await request('desktop.verify',{})).summary
   // The host has a single provider reader. Only share concurrent reads, never writes.
   let providerRead
   window.agentRequest=async(op,payload={})=>{
     if(op!=='Get')return (await request('agent.request',{...payload,op})).result
     if(!providerRead)providerRead=request('agent.request',{op}).finally(()=>{providerRead=null})
     return structuredClone((await providerRead).result)
   }
   window.discordRequest=async(op,payload={})=>{
     const revisions=op==='Save'?Object.fromEntries(profiles.map(p=>[p.prefix,p.setup?.revision])):undefined
     const knownRevision=op==='Send'&&discordState?.settings?discordState.settingsRevision:undefined
     const reply=await request('discord.request',{...payload,op,revisions,knownRevision})
     // The global listener merges the receipt before this promise resumes.
     return reply.type==='discord.delta'?discordState:reply.result
   }
   window.chrome?.webview?.addEventListener('message',({data})=>{
     if(data?.type==='discord.state'&&data.result)acceptDiscord(data.result)
     if(data?.type==='discord.channels')applyDiscordLabels(data)
     if(data?.type==='discord.delta'&&discordState){
       const counts=new Map()
       const messages=[...discordState.messages,...data.messages].reverse().filter(m=>{
         const count=(counts.get(m.channelId)||0)+1
         counts.set(m.channelId,count)
         return count<=100
       }).reverse()
       acceptDiscord({...discordState,connected:data.connected,status:data.status,messages},data.messages,true)
     }
     if(data?.type==='discord.server'){
       appendServerLogs(data.logs)
       if(Array.isArray(data.servers))acceptServers(data.servers)
     }
   })
   if(!window.eccLan)window.discordRequest('Get').catch(()=>window.eccDiagnostic('ERROR','Discord','Could not restore local Discord settings'))
   window.planningRequest=async(op,payload={})=>(await request('server.planning',{...payload,op})).result
   window.operationRequest=async(op,payload={})=>{
     const reply=await request('server.operations',{...payload,op})
     if(Array.isArray(reply.servers))acceptServers(reply.servers)
     return reply.result
   }
   window.chrome?.webview?.addEventListener('message',({data})=>{
     if(data?.type==='server.observations'){
       // File output is useful after a disconnect, but cannot prove ownership.
       appendServerLogs(data.logs)
       return
     }
     if(data?.type==='monitor.result'){
       appendServerLogs(data.logs)
       acceptServers(data.servers)
       return
     }
     if(data?.type==='operations.progress'){
       window.eccOperations.progress?.(data.item)
       record('Scheduled '+data.item.kind+' · ['+data.item.prefix+'] started','INFO','Program')
     }
     if(data?.type==='tools.deviceFailed'){
       record('Hytale could not open the approval page. Check your default browser and try the login button again.','ERROR','Program')
       return
     }
     if(data?.type==='operations.reply'||data?.type==='operations.tick')window.eccOperations.progress?.(null)
     if(data?.type!=='operations.tick')return
     appendServerLogs(data.logs)
     if(Array.isArray(data.servers))acceptServers(data.servers)
     if(data.error)record(data.error,'ERROR','Program')
     const h=data.result
     if(h)record(h.kind+' · ['+h.prefix+'] '+h.status+' · '+h.message,h.status==='Succeeded'?'INFO':'WARN','Program')
     if(!opsPage.hidden&&(h||data.error))window.eccOperations.refresh()
   })
   window.toolRequest=(tool,p,payload={},progress,files)=>{
     const send=onStage=>request('tools.'+tool,{...payload,prefix:p.prefix,profileRevision:p.setup.revision},
       onStage?event=>{onStage(event.stage);progress?.(event)}:progress,files)
     return tool==='game'&&window.eccOperations?.trackMod
       ?window.eccOperations.trackMod(p.prefix,payload?.operation,payload?.op,send,payload?.job):send()
   }
   if(!window.eccLan)window.openDeviceLink=url=>window.chrome.webview.postMessage({type:'tools.device',url})
 }
 if(window.eccLan)window.serverRequest=async(action,p,payload={})=>{
   const lan=window.eccLan
   if(action==='send'){
     const {mode,text}=payload
     const permission=mode==='chat'?'chat':mode==='command'?'commands':null
     if(!permission||!p?.online||serverLocked(p)||!p.lan.tools?.includes(permission))throw Error('Delivery unavailable for this server.')
     const version=p.lan.revision||(await lan.task('game','overview',p.prefix,{})).version
     if(!version||serverLocked(p)||!p.online)throw Error('Check server status before sending.')
     const result=await lan.task('game',mode,p.prefix,{text,version,confirmed:true})
     if(result?.outcome!=='adapter_returned')throw Error('Delivery unconfirmed. Check the server before retrying.')
     return {result}
   }
   return request('server.'+action.toLowerCase(),{...payload,prefix:p?.prefix})
 }
 else if(nativeProfiles)window.serverRequest=(action,p,payload={})=>request('server.'+action.toLowerCase(),p?{
   ...payload,prefix:p.prefix,profileRevision:p.setup.revision,pid:p.pid,started:action==='cancelrecovery'?p.recoveryDue:p.started
 }:{})
 if(nativeProfiles)window.configRequest=(operation,p,payload={})=>request('config.'+operation,{
   ...payload,prefix:p.prefix,profileRevision:p.setup.revision
 })
 const status=document.createElement('div')
 status.id='profileStatus'
 status.setAttribute('role','status')
 status.hidden=true
 $('.fleet-list').prepend(status)
 const addProfile=$('#addProfile')
 const library=profilesNav
 function merged(g,prefix,profile){
   const settings={...previewProfileDefaults(g.id,prefix,profile,g.capacity),...defaults.get(g.id),
     id:g.id,prefix,profile,credential:''}
   if(!protos.includes(settings.protocol))settings.protocol='Disabled'
   if(!priorities.includes(settings.priority))settings.priority='Default'
   return settings
 }
 function storedSettings(data){
   if(!data?.prefix||!data.profile)throw Error('Invalid profile returned by ECC.')
   const g=games.find(g=>g.id===data.id)??games.at(-1)
   const settings={...merged(g,data.prefix,data.profile),...data,id:g.id,prefix:data.prefix.toUpperCase(),credential:''}
   if(!protos.includes(settings.protocol)){
     record('Unrecognized protocol for '+data.prefix+'. Command preview disabled.','WARN','Program')
     settings.protocol='Disabled'
   }
   if(!Object.hasOwn(data,'args')){
     settings.args=''
     settings.argsHidden=true
   }
   return settings
 }
 if(nativeProfiles)window.profileMaintenance=async(p,tool,mode,password)=>{
   const {id,prefix,setup:{revision,protocol}}=p
   const {profile,detail}=await request('profiles.'+tool,{id,prefix,revision,protocol,mode,password})
   if(tool==='join'&&(p.setup?.revision!==revision||p.prefix!==prefix||profile?.prefix!==prefix||profile.revision!==revision))
     throw Error('Join lookup failed. Profile changed or disappeared. Reload profiles before retrying.')
   if(p.setup.revision!==revision||profile.prefix!==prefix)throw Error('Reload profiles before continuing.')
   if(tool!=='verify'&&mode!=='inspect')p.setup=storedSettings(profile)
   return detail
 }
 if(nativeProfiles)window.updateStoredProfile=async(p,changes)=>{
   const revision=p.setup?.revision
   if(!revision)throw Error('Reload ECC before editing this profile.')
   const {profile}=await request('profiles.update',{id:p.id,prefix:p.prefix,revision,changes})
   if(!profile?.revision||profile.prefix?.toUpperCase()!==p.prefix)throw Error('Reload ECC to confirm the saved version.')
   return storedSettings(profile)
 }
 function fromStore(data,restoring){
   const p=window.registerPreviewProfile(storedSettings(data),restoring)
   status.hidden=true
   return p
 }
 async function loadProfiles(){
   addProfile.disabled=library.disabled=true
   status.hidden=false
   status.textContent=window.eccLan?'Loading LAN server profiles…':'Loading local server profiles…'
   try{
     if(window.eccLan){
       const data=await window.eccLan.ready
       await window.eccLayout.load(request)
       window.eccLan.applySnapshot(window.eccLan.state||data)
       status.hidden=true
       library.disabled=false
       window.eccProfilesLoaded=true
       showDashboard()
       return true
     }
     await window.eccLayout.load(request)
     const result=await request('profiles.list')
     const presets=result.defaults??(await request('profiles.defaults')).profiles
     cacheDefaults(presets)
     for(const row of result.profiles)fromStore(row,true)
     showProfileIssues(result.issues||[])
     library.disabled=false
     record('Loaded '+profiles.length+' local server profiles. Server Control manages real local processes.','INFO','Program')
     await pollServers()
     openLocation()
     window.eccProfilesLoaded=true
     return true
   }catch(err){
     status.hidden=false
     status.textContent='Could not load profiles. '+err.message
     const retry=document.createElement('button')
     retry.textContent='Retry'
     retry.onclick=()=>location.reload()
     status.append(retry)
     record(status.firstChild.textContent,'ERROR','Program')
     window.eccProfilesLoaded=false
     return false
   }
 }
 let d,step,scan,unfinished=false,setupRoute='install',guideProgress=new Map()
 // Keep the credential outside the serializable profile draft and review page.
 let credentialMode='defer',pendingSecret
 function clearSecret(){
   pendingSecret=undefined
   const input=w.querySelector('[name=serverCredential]')
   if(input)input.value=''
 }
 w.addEventListener('close',clearSecret)
 const q=s=>w.querySelector(s)
 w.addEventListener('input',()=>{if(step>=0)unfinished=true},true)
 async function requestClose(){
   if(w.hasAttribute('aria-busy'))return
   if(!unfinished)return w.close()
   const draft=d
   const answer=await window.eccPatch.ask({
     title:'Discard new profile?',tone:'warning',
     message:'Discarding clears the unfinished setup. Return to keep editing this profile.',
     choices:[{value:'cancel',label:'Return to setup'},{value:'discard',label:'Discard profile',danger:true}]
   })
   if(answer==='discard'&&w.open&&draft===d&&!w.hasAttribute('aria-busy')){
     clearSecret()
     w.close()
   }
 }
 // Repeated native close requests may become non-cancelable in Chromium.
 w.setAttribute('closedby','none')
 document.addEventListener('keydown',event=>{
   if(event.key!=='Escape'||event.isComposing||event.defaultPrevented||!w.open)return
   if(!w.contains(event.target)&&(event.target!==document.body||document.querySelector('dialog[open]:not(#profileWizard)')))return
   event.preventDefault()
   if(!event.repeat)requestClose()
 })
 w.addEventListener('cancel',event=>{event.preventDefault();requestClose()})
 function fit(){
   const r=document.querySelector('main > section:not([hidden]):not(#metrics)').getBoundingClientRect()
   Object.assign(w.style,{top:r.top+'px',height:r.height+'px',width:Math.min(1080,r.width)+'px',left:Math.max(0,r.x+(r.width-1080)/2)+'px'})
 }
 window.addEventListener('resize',()=>{if(w.open)fit()})
 window.eccLaunchSource=wizardLaunchSource
 function wizardLaunchSource(d){
   const file=String(d.executable||'').trim()
   if(!file)return ['Choose a launch file','Launch arguments','Enter a server executable, JAR or BAT filename.']
   if(/\.cmd$/i.test(file))return ['CMD script · Unsupported','Script parameters','ECC supports managed copies of BAT files only. Choose a supported BAT or a direct launch file.']
   if(/\.lnk$/i.test(file))return ['Shortcut · Shortcut and ECC arguments','Additional shortcut arguments','Check the shortcut target for embedded arguments. ECC passes these additional arguments to the shortcut.']
   if(!/\.bat$/i.test(file))return ['Direct launch · ECC arguments','Server arguments','ECC supplies arguments to the launch target directly. RAM controls apply to supported Java launches. No batch copy is required.']
   if(d.launch==='Managed copy')return ['Managed batch · ECC overrides','ECC arguments for the managed copy','The BAT provides the base command. ECC can apply supported argument and RAM changes in a separate copy. After saving, use Server Manager → Launcher → Apply managed copy before starting.']
   return ['Original batch · Script arguments','Additional BAT parameters','The BAT contains its own server command. These parameters only take effect if the script uses them. For RAM or argument changes, choose Managed copy and check launcher support.']
 }
 function choose(g){
   credentialMode='defer'
   clearSecret()
   let i=nativeProfiles?1:2
   const stem=defaults.get(g.id)?.prefix||g.prefix
   const candidate=()=>i===1?stem:stem.slice(0,12-String(i).length)+i
   while(profiles.some(p=>p.prefix===candidate()))i++
   const prefix=candidate()
   const name=defaults.get(g.id)?.profile||(nativeProfiles&&g.id==='spt'?'Single Player Tarkov':g.name)
   d={config:'',...merged(g,prefix,i===1?name:name+' '+i)}
   const global=window.eccPreferences
   if(global?.DesktopProcessPriority && global.DesktopProcessPriority!=='Default')d.priority=global.DesktopProcessPriority
   if(global?.AutoSaveEnabled)d.save=global.AutoSaveIntervalMinutes
   if(global?.ScheduledRestartEnabled){
     d.auto=true
     d.restart=Math.max(1,Math.round(global.ScheduledRestartHours*60))
     d.warning=Math.min(d.warning,d.restart-1)
   }
   if(nativeProfiles){
     d.overrideExecutable=false
     d.overrideArgs=false
   }
   if(nativeProfiles&&!defaults.get(g.id)?.directory)d.directory=''
   if(scan){
     d.directory=scan.folder
     d.config=scan.config
     if(scan.launcher){
       const jar=/\.jar$/i.test(scan.launcher)
       d.executable=jar&&!nativeProfiles?'java.exe':scan.launcher
       if(nativeProfiles)d.overrideExecutable=true
       if(!nativeProfiles)d.args=jar?`-jar "${scan.launcher}" nogui`:''
     }
   }
 }
 let issues=[],refreshing=false
 function showProfileIssues(next){
   issues=next
   status.hidden=!!profiles.length&&!issues.length
   status.classList.toggle('profile-warning',!!issues.length)
   addProfile.disabled=!!issues.length
   if(!issues.length){
     status.textContent=profiles.length?'':'No profiles yet. Choose Add profile to set up your first server.'
     return
   }
   const message=issues.length+' profile file'+(issues.length===1?' needs':'s need')+' attention. '+profiles.length+' available.'
   status.textContent=message
   const review=document.createElement('button')
   review.type='button'
   review.textContent='Review files'
   review.onclick=showProfiles
   status.append(review)
   record(message,'WARN','Program')
 }
 // Refresh the source definitions without navigating away from an editor.
 window.eccRefreshCommands=async()=>{
   if(!nativeProfiles||refreshing||serverBatch||pendingChanges.size)throw Error('Wait for ongoing work to finish.')
   const started=performance.now(),generation=window.eccDraftGeneration()
   const original=new Map(profiles.map(p=>[p.prefix,p.setup.revision]))
   const trace=(level,text)=>window.eccDiagnostic(level,'Profiles',text,performance.now()-started)
   refreshing=true
   trace('DEBUG','Checking saved profiles and command definitions.')
   try{
     const result=await request('profiles.list')
     const presets=result.defaults??(await request('profiles.defaults')).profiles
     if(result.issues?.length){showProfileIssues(result.issues);throw Error('Review the files in Profiles before refreshing commands.')}
     const rows=new Map(result.profiles.map(row=>[row.prefix.toUpperCase(),storedSettings(row)]))
     if(rows.size!==result.profiles.length||original.size!==profiles.length||serverBatch||pendingChanges.size||
        window.eccDraftGeneration()!==generation)throw Error('Profiles, work or drafts changed. Review and retry.')
     const changed=[]
     for(const p of profiles){
       const row=rows.get(p.prefix)
       if(!row||row.id!==p.id||original.get(p.prefix)!==p.setup.revision)
         throw Error('A profile was removed, replaced or renamed. Review Profiles before reloading the interface.')
       const cmd=p.tools?.['Server Commands']
       if(cmd?.busy||cmd?.draft?.trim())throw Error('Finish or clear the pending command for '+p.prefix+' first.')
       if(row.revision===p.setup.revision)continue
       const windows=p===sim?[...desk.querySelectorAll('.window')]:p.windows
       if(p.online||p.pending||p.recoveryDue||serverLocked(p)||windows.some(w=>w.dataset.name!=='Server Control')||
          window.eccToolDrafts(p))throw Error('Saved settings changed for '+p.prefix+'. Stop it and resolve open tools or drafts before refreshing.')
       changed.push([p,row])
     }
     for(const [p,row] of changed){
       p.setup=row;p.profile=row.profile;p.capacity=Number(row.capacity);p.auto=row.auto
       p.nav.dataset.tip=p.name+' · '+p.profile
       delete p.editor;delete p.tools
       window.initializePreviewEditor(p)
     }
     defaults.clear()
     cacheDefaults(presets)
     for(const row of result.profiles)if(!original.has(row.prefix.toUpperCase()))fromStore(row,true)
     for(const p of profiles){
       if(!p.tools)continue
       delete p.tools.roster;delete p.tools.target
       const s=p.tools['Server Commands']
       if(s){
         Object.assign(s,{loading:null,loaded:null,entries:[],total:0,selected:null,recipient:null,details:null,offset:0})
         s.paint?.()
       }
     }
     showProfileIssues([]);display();pollServers()
     trace('CONTEXT','Rechecked '+profiles.length+' profiles. Cleared obsolete catalog selections and player targets.')
     return 'Checked '+profiles.length+' profiles. Updated '+changed.length+' and added '+(profiles.length-original.size)+'. Open command catalogs will fetch fresh entries.'
   }catch(e){trace('ERROR','Command and profile refresh could not finish. Review profile status before retrying.');throw e}
   finally{refreshing=false;window.eccProfilesLibrary?.refreshIfVisible();trace('PERF','Profile and command refresh finished.')}
 }
 async function refreshLibrary(){
   if(refreshing||checking)return
   refreshing=true
   const output=lookup('output')
   syncControls()
   output.textContent='Checking local profile files…'
   try{
     const result=await request('profiles.list')
     const current=new Map(profiles.map(p=>[p.prefix,p]))
     const changed=new Set(current.keys())
     let added=0
     for(const row of result.profiles){
       const p=current.get(row.prefix)
       if(!p){fromStore(row,true);added++}
       else if(p.setup?.revision===row.revision)changed.delete(row.prefix)
     }
     // Never replace an active identity or overwrite an editor draft on rescan.
     showProfileIssues(result.issues||[])
     display()
     if(added)pollServers()
     const message=changed.size
       ? 'Saved files changed or disappeared for '+[...changed].join(', ')+'. Existing desktops kept. Restart ECC after reviewing unsaved work.'
       : added+(added===1?' profile':' profiles')+' added. '+issues.length+(issues.length===1?' file needs':' files need')+' attention.'
     window.eccDiagnostic?.(changed.size?'ERROR':'CONTEXT','Profiles','Rechecked files. Added '+added+', changed or missing '+changed.size+', skipped '+issues.length)
     refreshing=false
     for(const p of profiles)checks.delete(p)
     if(!page.hidden){mountLibrary(false);lookup('output').textContent=message}
   }catch(err){
     if(output.isConnected)output.textContent='Recheck failed. '+err.message
     window.eccDiagnostic?.('ERROR','Profiles','Profile recheck failed. Kept the current desktops.')
   }finally{refreshing=false;syncControls()}
 }
 // Changing a profile identity invalidates desktop windows, log destinations and
 // cached route choices. Reuse the host's normal page reload only after review.
 function reloadBlocker(p){
   if(refreshing||serverBatch||window.eccChangesPending()||profiles.some(row=>row.pending||row.editor?.saving||row.editor?.workspace?.busy))
     return 'Wait for pending operations and file writes to finish.'
   if(p&&(serverLocked(p)||p.online||p.recoveryDue))return 'Stop this server, cancel any retry and wait for a confirmed stopped status.'
   for(const row of profiles){
     if(window.eccToolDrafts?.(row))return 'Resolve unsaved work for '+row.prefix+' first.'
     const e=row.editor
     if(e&&(Object.values(e.drafts).some(d=>Object.keys(d).length)||
        [...e.docs,...(e.workspace?.tabs.values()||[])].some(doc=>doc.draft!==doc.text||doc.changes?.size)))
       return 'Save or discard unsaved editor changes for '+row.prefix+' before reloading.'
   }
   if(message.value.trim()||[...drafts.values()].some(text=>text.trim()))return 'Send or clear unsent Live Logs messages first.'
   for(const [label,app] of [['Discord',window.eccDiscord],['AI Agents',window.eccAgents],['Settings',window.eccSettings]])
     if(app?.hasDraft?.())return 'Finish pending work or clear drafts in '+label+' first.'
 }
 window.eccUpdateBlocker=()=>{
   if(window.eccProfilesLoaded!==true||serverLost||serverStatusError)return 'Wait for startup and a connected Server Control session.'
   if(w.open||document.querySelector('dialog[open]'))return 'Close open dialogs first.'
   if(!window.eccOperations?.idleForUpdate())return 'Finish active jobs and review any recovery prompts first.'
   return reloadBlocker()||profiles.some(p=>serverLocked(p)||p.online||p.players>0||p.recoveryDue||p.launcherPending||
     !headerStatusFresh(p,serverStatusError,Date.now()))&&'Stop all servers, cancel retries and wait for a fresh stopped status.'
 }
 window.eccSafeToUpdate=()=>!window.eccUpdateBlocker()
 async function changeLibrary(op,item,newPrefix){
   if(page.hasAttribute('aria-busy')||checking)return
   const {prefix,id}=item
   const p=profiles.find(row=>row.prefix===prefix)
   const revision=op==='restore'?item.revision:item.setup.revision
   const output=lookup('output')
   const check=()=>reloadBlocker(p)||((p?.setup?.revision||'')!==revision?'The profile changed. Reopen Recovery copies or reload ECC.':'')
   const blocked=check()
   if(blocked)return output.textContent=blocked
   const label={rename:'Rename prefix',remove:'Remove profile',restore:'Restore copy'}[op]
   const detail=op==='rename'?'Change '+prefix+' to '+newPrefix+'. ECC moves the layout and Discord assignments. Affected schedules pause. Review and save schedules and Discord permissions again before use.':
     op==='remove'?'ECC keeps a recovery copy and leaves game files intact. The prefix remains reserved.':
     'Use the copy from '+new Date(item.saved).toLocaleString()+'. '+(p?'This replaces the current profile. ':'')+'Review credentials, routes and automation after restoring.'
   const answer=await window.eccPatch.ask({title:label+' · '+item.profile+' ['+prefix+']?',tone:'warning',
     message:detail+' ECC will reload the interface. Open windows will close and other unsaved tool inputs will be lost.',
     choices:[{value:'cancel',label:'Cancel'},{value:op,label:label+' & reload',danger:true}]})
   if(answer!==op||page.hidden||!output.isConnected)return
   const changed=check()
   if(changed)return output.textContent=changed
   const payload={prefix,id,revision}
   if(op==='restore')payload.copy=item.copy
   if(op==='rename')payload.newPrefix=newPrefix
   page.setAttribute('aria-busy','true')
   document.body.inert=true
   output.textContent='Checking dependencies and saving…'
   window.eccDiagnostic?.('CONTEXT','Profiles','Operator confirmed '+op+' for '+prefix)
   try{
     const result=await request('profiles.'+op,payload)
     if(op==='remove'?!result.removed:result.profile?.prefix!==(newPrefix||prefix))
       throw Error('Unexpected response. Reload ECC to check the saved profiles before retrying.')
     window.eccDiagnostic?.('CONTEXT','Profiles','Completed '+op+' for '+prefix+'. Reloading desktop profiles.')
     output.textContent='Saved. Reloading ECC…'
     location.reload()
   }catch(err){
     window.eccDiagnostic?.('ERROR','Profiles','Unable to confirm '+op+' for '+prefix+'. Review the profile journal before retrying.')
     output.textContent=err.message
     page.removeAttribute('aria-busy')
     document.body.inert=false
   }
 }
 // Portable templates carry only typed wizard fields. Never spread an imported
 // object into a profile, or copy paths, arguments, credentials or startup flags.
 const limits={port:[1,65535],capacity:[1,9999],remote:[1,65535],ram:[1,512],
   restart:[1,2147483647],warning:[0,1440],save:[1,2147483647],retries:[0,50],
   poll:[1,300],cpu:[1,100],memory:[1,100],restartDelay:[0,300],idleFirst:[0,10080],idleEmpty:[0,10080]}
 const flags=['waiting','auto','drain','backup','monitor','useIntervals']
 function portableSettings(source){
   const settings={}
   for(const [key,[min,max]] of Object.entries(limits)){
     const v=source[key]
     if((key==='ram'||key==='remote')&&v===''){settings[key]='';continue}
     if(!Number.isInteger(v)||v<min||v>max)throw Error('Check the '+key+' value before continuing.')
     settings[key]=v
   }
   for(const key of flags){
     if(typeof source[key]!=='boolean')throw Error('Check the '+key+' setting before continuing.')
     settings[key]=source[key]
   }
   if(!priorities.includes(source.priority)||!protos.includes(source.protocol))throw Error('Unsupported priority or protocol.')
   return {...settings,priority:source.priority,protocol:source.protocol}
 }
 function portableName(value){
   if(typeof value!=='string'||!value.trim()||value.length>256||
      /[\\\x00-\x1F\x7F-\x9F]|^\s*(?:[A-Za-z]:|\/)/.test(value))
     throw Error('Use a profile name without file paths or control characters.')
   return value
 }
 function templateFor(p){
   const settings=portableSettings(nativeProfiles?p.setup:p.editor?.s??p.setup??previewProfileDefaults(p.id,p.prefix,p.profile,p.capacity))
   return {format:'ECC.Profile.v1',id:p.id,profile:portableName(p.profile),prefix:p.prefix,settings}
 }
 function beginTemplate(t,duplicate=false){
   const game=games.find(g=>g.id===t?.id)
   if(t?.format!=='ECC.Profile.v1'||!game||typeof t.prefix!=='string'||!/^[A-Z0-9_-]{1,32}$/.test(t.prefix)||
     !t.settings||typeof t.settings!=='object')throw Error('Select an ECC profile template exported from Profiles.')
   portableName(t.profile)
   const settings=portableSettings(t.settings)
   if(Object.keys(t.settings).length!==Object.keys(settings).length||Object.keys(t).length!==5)
     throw Error('Unexpected template fields. Export a fresh ECC profile template.')
   if(profilesPage.hidden||issues.length||refreshing||w.open)return
   scan=null
   choose(game)
   if(!duplicate&&/^[A-Z0-9]{1,12}$/.test(t.prefix)&&!profiles.some(p=>p.prefix===t.prefix))d.prefix=t.prefix
   Object.assign(d,settings,{profile:duplicate?t.profile.slice(0,23)+' copy':t.profile.slice(0,28),boot:false})
   if(nativeProfiles)d.directory=''
   render(1)
   fit()
   w.showModal()
   q('output').textContent=(duplicate?'Duplicate':'Imported template')+' · Review ports and launch settings. Paths, arguments and credentials are omitted. Start with ECC is off.'
   window.eccDiagnostic?.('CONTEXT','Profiles',duplicate?'Prepared duplicate for review.':'Prepared imported template for review.')
 }
 const page=profilesPage
 const lookup=s=>page.querySelector(s)
 const checks=new WeakMap()
 const verdicts={blocked:'Blocked',mismatch:'Mismatch',pending:'Pending',optional:'Optional',ready:'Ready',untested:'Untested'}
 let selected,rows=[],checking=null,filterFrame=0,collator
 function element(parent,tag,text,cls){
   const el=document.createElement(tag)
   if(cls)el.className=cls
   if(text)el.textContent=text
   parent.append(el)
   return el
 }
 function action(parent,text,fn,cls){
   const b=element(parent,'button',text,cls)
   b.type='button'
   b.onclick=fn
   return b
 }
 function problem(err){
   lookup('output').textContent=err.message
   window.eccDiagnostic?.('ERROR','Profiles','Profile template action failed. Review the selected file and settings.')
 }
 async function exportTemplate(p,button){
   const started=performance.now()
   const output=lookup('output')
   button.disabled=true
   try{
     const filename=p.prefix+'.ecc-profile.json'
     const template=JSON.stringify(templateFor(p),null,2)
     window.eccDiagnostic?.('DEBUG','Profiles','Preparing portable profile template.')
     if(nativeProfiles){
       const result=await request('profiles.export',{filename,template})
       if(result.cancelled){output.textContent='Export cancelled.';return}
       if(result.ok!==true)throw Error('Could not confirm profile template export.')
     }else{
       const a=document.createElement('a')
       a.href=URL.createObjectURL(new Blob([template],{type:'application/json'}))
       a.download=filename
       a.click()
       setTimeout(()=>URL.revokeObjectURL(a.href),30000)
     }
     output.textContent=(nativeProfiles?'Saved':'Requested download of')+' portable template. Paths, arguments and credentials excluded.'
     window.eccDiagnostic?.('CONTEXT','Profiles','Portable template export requested.')
   }catch(err){problem(err)}
   finally{
     button.disabled=false
     window.eccDiagnostic?.('PERF','Profiles','Template export including file selection.',performance.now()-started)
   }
 }
 function paintHealth(row){
   const {p,health,requirement}=row
   if(checking===p){
     health.dataset.severity='checking'
     health.textContent='Checking…'
     requirement.title=requirement.textContent='Reviewing settings and files'
     return
   }
   const result=checks.get(p)
   const detail=result?.revision===p.setup?.revision?result?.detail:null
   const severity=detail?.severity||'untested'
   health.dataset.severity=severity
   health.textContent=verdicts[severity]||'Untested'
   requirement.textContent=detail?.findings?.find(f=>f.severity===severity)?.message||detail?.message||
     (window.eccLan?'Server paths are private to the host.':nativeProfiles?(!p.setup.directory?'Missing server folder':!p.setup.executable?'Missing launcher':'Verify settings and files'):'Preview · Files untested')
   requirement.title=requirement.textContent
 }
 function updateRows(){
   let changed=false
   for(const row of rows){
     const state=row.p.nav.dataset.state
     if(row.state.textContent!==state){
       row.state.textContent=row.state.dataset.state=state
       changed=true
     }
     if(row.revision!==row.p.setup?.revision||(!window.eccLan&&row.p.setup?.waiting&&row.lastSetupState!==state)){
       row.revision=row.p.setup?.revision;row.lastSetupState=state
       checks.delete(row.p)
       scheduleHealth()
       paintHealth(row)
       changed=true
       if(row.p===selected)showDetails(selected)
     }
   }
   if(changed)queueFilter()
 }
 function queueFilter(){
   if(!filterFrame)filterFrame=requestAnimationFrame(()=>{filterFrame=0;if(!page.hidden)filterRows()})
 }
 function filterRows(){
   const start=performance.now(),term=lookup('[type=search]').value.trim().toLowerCase()
   const mode=lookup('#libraryFilter').value,sort=lookup('#librarySort').value,list=lookup('.pl-list')
   const value=r=>sort==='game'?r.p.gameName??r.p.name:sort==='status'?r.state.textContent:sort==='health'?r.health.textContent:r.p[sort]
   if(sort!=='default')collator??=new Intl.Collator(undefined,{numeric:true})
   const sorted=sort==='default'?rows:[...rows].sort((a,b)=>collator.compare(value(a),value(b)))
   let next=list.firstElementChild,count=0,first,visible=false
   for(const row of sorted){
     const {p,button,health,state}=row
     const match=(mode==='all'||(mode==='review'?!['ready','untested','checking'].includes(health.dataset.severity):
       mode==='untested'?health.dataset.severity==='untested':state.textContent===mode))&&row.label.includes(term)
     button.hidden=!match
     if(!match)continue
     if(button!==next)list.insertBefore(button,next)
     next=button.nextElementSibling
     count++
     first??=p
     if(selected===p)visible=true
   }
   lookup('.pl-count').textContent=count+' / '+rows.length
   const empty=lookup('.pl-empty')
   empty.hidden=count>0
   empty.textContent=rows.length?'No matching profiles.':'Create a profile or import a template to get started.'
   if(!visible&&selected!==null)showDetails(first)
   window.eccDiagnostic?.('PERF','Profiles','Filtered the profile library.',performance.now()-start)
 }
 function showDetails(p){
   selected=p
   for(const row of rows){
     const pressed=String(row.p===p)
     if(row.button.getAttribute('aria-pressed')!==pressed)row.button.setAttribute('aria-pressed',pressed)
   }
   // A new pane starts at the top without forcing layout of the new page.
   const previous=lookup('.pl-details'),side=previous.cloneNode(false)
   previous.replaceWith(side)
   if(!p)return
   element(side,'h3',p.profile+' ['+p.prefix+']')
   element(side,'small',(p.gameName??p.name)+' · Player limit '+p.capacity)
   const tools=element(side,'div','','pl-actions')
   const open=name=>{switchDesktop(p);bringTool(name)}
   const lan=window.eccLan
   action(tools,'Edit profile',()=>open('Profile Editor'),'primary').disabled=!!lan&&!lan.granted(p.prefix,'profile')
   action(tools,'Server Manager',()=>open('Server Manager')).disabled=!!lan&&!lan.granted(p.prefix,'verify')
   action(tools,'Duplicate',()=>{try{beginTemplate(templateFor(p),true)}catch(err){problem(err)}},'pl-new').disabled=!!issues.length||refreshing
   action(tools,'Export',e=>exportTemplate(p,e.currentTarget)).disabled=!!lan
   if(nativeProfiles){
     const rename=action(tools,'Rename prefix',()=>{fields.hidden=!fields.hidden;if(!fields.hidden)input.focus()})
     rename.className='pl-rename-button'
     rename.disabled=!!issues.length||!!checking||refreshing
     action(tools,'Remove',()=>changeLibrary('remove',p),'remove-profile').disabled=!!checking||refreshing
     const fields=element(side,'div','','pl-rename')
     fields.hidden=true
     const input=element(fields,'input')
     input.setAttribute('aria-label','New prefix for '+p.prefix)
     input.maxLength=12
     input.placeholder='New prefix'
     const save=()=>{
       const next=input.value.trim().toUpperCase()
       if(!/^[A-Z0-9]{1,12}$/.test(next)||profiles.some(row=>row.prefix===next))
         return lookup('output').textContent='Enter a unique prefix using 1–12 letters or numbers.'
       changeLibrary('rename',p,next)
     }
     input.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();save()}}
     action(fields,'Review rename',save)
   }
   const health=element(side,'div','','pl-health')
   element(health,'strong','Config health')
   if(lan){
     const allowed=lan.granted(p.prefix,'verify')
     action(health,'Verify',()=>verify([p]),'pl-lan-check').disabled=!allowed||!!checking||refreshing
     action(health,'Connection Checks',()=>open('Connection Checks')).disabled=!allowed
     const result=checks.get(p)
     if(checking===p)element(side,'small','Checking saved settings and files…')
     else if(result?.detail&&result.revision===p.setup?.revision)
       element(side,'small',result.time+' · '+verdicts[result.detail.severity]+' · '+result.detail.message)
     else if(!allowed)element(side,'small','This account needs Verify permission for this profile.')
     for(const btn of tools.querySelectorAll('.pl-new,.pl-rename-button,.remove-profile'))btn.disabled=true
     element(side,'small','Use the server PC to create, import, export, rename, remove or recover profiles. File paths stay on that PC.','pl-note')
     return
   }
   if(nativeProfiles)action(health,'Verify',()=>verify([p])).disabled=!!checking||refreshing
   const result=checks.get(p)
   if(checking===p)element(side,'small','Checking saved settings and files…')
   else if(result?.detail&&result.revision===p.setup?.revision){
     element(side,'small','Offline check · '+result.time+' · No connections tested'+(p.setup.waiting?' · First-run setup pending. After the first clean shutdown, verify again and review the generated settings.':''))
     window.renderProfileChecks(side,p,result.detail,()=>switchDesktop(p))
   }else element(side,'small',nativeProfiles?'Verify to check for missing requirements on disk. No connections will be tested.':'Desktop preview · File verification and recovery require the desktop host.')
   element(side,'small','Duplicate and Export use a template without local paths, launch arguments or credentials.','pl-note')
 }
 function syncControls(){
   const busy=!!checking||refreshing
   page.toggleAttribute('data-checking',busy)
   lookup('.pl-list').setAttribute('aria-busy',String(busy))
   if(window.eccLan){
     for(const button of page.querySelectorAll('.recheck,.pl-recover,.pl-new,.remove-profile,.pl-rename-button'))button.disabled=true
     lookup('.pl-verify').disabled=busy||!profiles.some(p=>window.eccLan.granted(p.prefix,'verify'))
     const single=lookup('.pl-lan-check')
     if(single)single.disabled=busy||!window.eccLan.granted(selected.prefix,'verify')
     return
   }
   lookup('.pl-verify').disabled=busy||!profiles.length
   lookup('.recheck').disabled=lookup('.pl-recover').disabled=busy
   for(const button of page.querySelectorAll('.pl-new'))button.disabled=refreshing||!!issues.length
   for(const button of page.querySelectorAll('.remove-profile,.pl-health button,.pl-rename button'))button.disabled=busy
   const rename=lookup('.pl-rename-button')
   if(rename)rename.disabled=busy||!!issues.length
 }
 let healthTimer
 function scheduleHealth(){
   if(!nativeProfiles||page.hidden)return
   clearTimeout(healthTimer)
   healthTimer=setTimeout(()=>{
     if(page.hidden||checking||refreshing)return
     const now=performance.now()
     const targets=profiles.filter(p=>{
       if(window.eccLan&&(!p.setup?.revision||!window.eccLan.granted(p.prefix,'verify')))return false
       const last=checks.get(p)
       return !last||last.revision!==p.setup?.revision||now-last.checkedAt>=60000
     })
     if(targets.length)verify(targets)
   },50)
 }
 async function verify(targets){
   if(checking||refreshing||!targets.length)return
   const output=lookup('output'),summary=lookup('.pl-summary')
   if(!issues.length)output.textContent='' // Keep file errors visible during background health checks.
   const counts={}
   let completed=0
   try{
     for(const p of targets){
       if(!summary.isConnected||page.hidden)return
       checking=p
       if(!completed)syncControls()
       const row=rows.find(row=>row.p===p)
       paintHealth(row)
       if(selected===p)showDetails(p)
       const revision=p.setup.revision,started=performance.now()
       summary.textContent='Checking '+p.profile+' ['+p.prefix+'] · '+completed+' of '+targets.length+' reviewed · No connections tested'
       window.eccDiagnostic?.('DEBUG','Profiles','Checking saved settings and files for '+p.prefix+'.')
       let detail
       try{
         detail=window.eccLan?await window.eccLan.verifyProfile(p):await window.profileMaintenance(p,'verify','offline')
         if(!detail?.severity)throw Error('No verification results returned.')
         window.eccDiagnostic?.('CONTEXT','Profiles',p.prefix+' offline review finished · '+detail.severity+'. No connection attempted.')
       }catch(err){
         detail={severity:'untested',message:err.message}
         // The host records the failed request once. Keep the guidance on this
         // row, and still report failures that arose before a reply arrived.
         if(err?.reported!==true)window.eccDiagnostic?.('ERROR','Profiles','Could not finish offline checks for '+p.prefix+'.')
       }finally{window.eccDiagnostic?.('PERF','Profiles','Offline profile review '+p.prefix,performance.now()-started)}
       if(!summary.isConnected||page.hidden)return
       checking=targets[completed+1]??null
       completed++
       counts[detail.severity]=(counts[detail.severity]||0)+1
       if(revision===p.setup?.revision)checks.set(p,{revision,detail,time:new Date().toLocaleTimeString(),checkedAt:performance.now()})
       paintHealth(row)
       if(selected===p)showDetails(p)
       queueFilter()
     }
     summary.textContent=completed+' reviewed · '+Object.entries(counts).map(([k,v])=>v+' '+k).join(' · ')+'. No connections tested.'
   }finally{
     const interrupted=checking
     checking=null
     syncControls()
     if(!summary.isConnected||profiles.some(p=>!checks.has(p)&&(!window.eccLan||p.setup?.revision&&window.eccLan.granted(p.prefix,'verify'))))scheduleHealth()
     if(interrupted&&!page.hidden){
       const row=rows.find(row=>row.p===interrupted)
       if(row)paintHealth(row)
       if(selected===interrupted)showDetails(interrupted)
     }
   }
 }
 async function recovery(){
   showDetails(null)
   const pane=element(lookup('.pl-details'),'div','','pl-copies')
   element(pane,'h3','Recovery copies')
   const summary=element(pane,'small','Reading local copies…')
   try{
     const {copies,skipped}=await request('profiles.recoveries',{})
     if(page.hidden||!pane.isConnected)return
     summary.textContent=copies.length?'Choose a copy to review before restoring.':'No local recovery copies available.'
     if(skipped)element(pane,'small',skipped+' unreadable copies skipped. Review the local recovery files.','profile-warning')
     let offset=0
     const more=action(pane,'Show more',()=>{
       const end=Math.min(offset+20,copies.length)
       for(;offset<end;offset++){
         const item=copies[offset],card=element(pane,'div','','pl-copy')
         element(card,'strong',item.profile+' ['+item.prefix+']')
         element(card,'small',(item.kind==='removed'?'Removed':'Backup')+' · '+new Date(item.saved).toLocaleString())
         if(item.blocked)element(card,'small',item.blocked,'profile-warning')
         else action(card,'Restore copy',()=>changeLibrary('restore',item))
       }
       more.hidden=offset===copies.length
       pane.append(more)
     })
     more.click()
   }catch(err){summary.textContent=err.message}
 }
 let preparedLibrary=false
 function mountLibrary(returning=true,preparing=false){
   const start=performance.now()
   const prepared=preparedLibrary
   preparedLibrary=false
   // Only reuse unchanged local rows. A LAN session must bind its controls
   // against current permissions on every visit.
   if(prepared&&returning&&!window.eccLan&&!issues.length&&rows.length===profiles.length&&
      rows.every((row,i)=>row.p===profiles[i]&&row.revision===row.p.setup?.revision)){
     window.eccDiagnostic?.('DEBUG','Profiles','Refreshing prepared library controls before first display.')
     updateRows()
     syncControls()
     scheduleHealth()
     window.eccDiagnostic?.('CONTEXT','Profiles','Opened profile library.')
     window.eccDiagnostic?.('PERF','Profiles','Opened prepared profiles library.',performance.now()-start)
     return
   }
   // A saved position only applies to the same ordered profiles and filters.
   const previous=!prepared&&returning&&rows.length&&rows.length===profiles.length&&
     rows.every((row,i)=>row.p===profiles[i])&&lookup('.pl-list')
   const offset=previous&&previous.scrollTop
   const fields=previous&&[...lookup('.pl-tools').children].map(el=>el.value)
   // A completed offline summary remains valid on return until the next check.
   // Never carry a progress message or saved result across a profile revision.
   const summary=previous&&!checking&&rows.every(row=>row.revision===row.p.setup?.revision&&checks.get(row.p)?.revision===row.revision)&&lookup('.pl-summary').textContent
   window.eccDiagnostic?.('DEBUG','Profiles','Preparing the profiles library.')
   page.innerHTML=`<div class="pl-heading"><h2>${icon('Profiles')} Profiles Library</h2>
     <strong class="pl-count" role="status"></strong><i></i></div>
     <div class="pl-body"><div class="pl-table">
       <div class="pl-tools"><input type="search" placeholder="Search by game, profile or ID" aria-label="Search by game, profile or ID">
         <select id="libraryFilter" aria-label="Filter profiles"><option value="all">All profiles</option>
           <option>Running</option><option>Offline</option><option>Pending</option><option>Attention</option><option>Unknown</option>
           <option value="review">Needs review</option><option value="untested">Untested</option></select>
         <select id="librarySort" aria-label="Sort profiles"><option value="default">Library order</option><option value="profile">Profile A–Z</option>
           <option value="game">Game A–Z</option><option value="prefix">ID A–Z</option><option value="status">Status</option><option value="health">Config health</option></select></div>
       <div class="pl-columns"><span>Profile / Game</span><span>ID</span><span>Status</span><span>Config health / Requirements</span></div>
       <div class="pl-list"></div><div class="pl-empty" hidden></div>
     </div><aside class="pl-details" aria-label="Profile details"></aside></div>
     <div class="pl-summary" role="status"></div><output role="alert"></output>`
   const heading=lookup('.pl-heading'),list=lookup('.pl-list')
   if(nativeProfiles){
     action(heading,'Recheck files',refreshLibrary,'recheck')
     action(heading,'Recovery copies',recovery,'pl-recover')
     action(heading,'Verify all',()=>verify(profiles.filter(p=>!window.eccLan||window.eccLan.granted(p.prefix,'verify'))),'pl-verify')
   }
   const picker=element(heading,'input')
   picker.hidden=true
   picker.type='file'
   picker.accept='.json'
   picker.onchange=async()=>{
     const file=picker.files[0]
     if(!file)return
     picker.value=''
     const started=performance.now()
     try{
       window.eccDiagnostic?.('DEBUG','Profiles','Reading a portable profile template.')
       if(file.size>16384)throw Error('Choose an ECC profile template under 16 KiB.')
       const data=await file.text()
       if(picker.isConnected)beginTemplate(JSON.parse(data))
     }catch(err){problem(err instanceof SyntaxError?Error('Invalid JSON. Choose an ECC profile template.'):err)}
     finally{window.eccDiagnostic?.('PERF','Profiles','Read profile template.',performance.now()-started)}
   }
   action(heading,'Import',()=>picker.click(),'pl-new').disabled=!!issues.length
   action(heading,'＋ Create profile',()=>window.openProfileWizard(true),'primary pl-new').disabled=!!issues.length
   if(issues.length){
     const warning=element(page,'div','','profile-warning')
     heading.after(warning)
     element(warning,'strong','Repair these files in Profiles, then recheck. Creation and renaming are paused.')
     for(const issue of issues)element(warning,'div',issue.file+' · '+issue.message)
   }
   for(const [i,field] of [...lookup('.pl-tools').children].entries()){
     if(fields)field.value=fields[i]
     field.oninput=queueFilter
   }
   rows=profiles.map(p=>{
     const button=action(list,'',()=>showDetails(p),'pl-row')
     const name=element(button,'span','','pl-name')
     name.insertAdjacentHTML('afterbegin',icon(p.id))
     element(name,'strong',p.profile)
     element(name,'small',p.gameName??p.name)
     element(button,'b',p.prefix)
     const state=element(button,'span',p.nav.dataset.state)
     state.dataset.state=p.nav.dataset.state
     const info=element(button,'span','','pl-info')
     const health=element(info,'strong'),requirement=element(info,'small')
     const label=[p.name,p.gameName,p.profile,p.prefix,p.id].join(' ').toLowerCase()
     const row={button,label,p,state,health,requirement,revision:p.setup?.revision,lastSetupState:p.nav.dataset.state}
     paintHealth(row)
     return row
   })
   showDetails(selected&&profiles.includes(selected)?selected:profiles[0])
   if(nativeProfiles)syncControls()
   filterRows()
   if(summary)lookup('.pl-summary').textContent=summary
   if(offset)list.scrollTop=offset
   preparedLibrary=preparing
   window.eccDiagnostic?.('CONTEXT','Profiles',preparing?'Prepared profile rows. File checks wait until Profiles opens.':'Opened profile library.')
   scheduleHealth()
   window.eccDiagnostic?.('PERF','Profiles','Built the profiles library.',performance.now()-start)
 }
 window.eccProfilesLibrary={mount:mountLibrary,update:updateRows,refreshIfVisible(){if(!page.hidden)mountLibrary(false)}}
 const steamGuides={
   vh:{steps:[
     'Check for valheim_server.exe. If you only see valheim.exe, return to Steam Tools and open Valheim Dedicated Server. In the server folder, copy start_headless_server.bat and paste it alongside the original. Rename the copy FirstWorld.bat. Keep the original for updates.',
     'Right-click FirstWorld.bat and choose Edit in Notepad. On the valheim_server line, keep the quotes. Set -name to the public name, -world to your save name and -password to a private password. Leave -port at 2456 if ports 2456 and 2457 are free. Save the copy as a BAT, never as a TXT file.',
     'Run FirstWorld.bat once. Wait for “Game server connected”, then press Ctrl+C and wait for exit. If it closes early, recheck the filename and settings before continuing. Copy the folder path from File Explorer into ECC. Choose FirstWorld.bat and Original launch mode. Leave the additional parameters blank. Keep -world unchanged to reopen this save. The default admin list is %USERPROFILE%\\AppData\\LocalLow\\IronGate\\Valheim\\adminlist.txt.'
   ],links:[['Valheim server guide','https://www.valheimgame.com/support/a-guide-to-dedicated-servers/']]},
   dz:{steps:[
     'Back up serverconfig.xml in the server folder. Check ServerName, ServerPort, GameWorld and GameName. Keep the world and save name consistent for an existing game.',
     'Run startdedicated.bat from that folder. Check its -configfile argument points to your XML. Wait for world generation to finish. Use shutdown in the server console or an authorized admin console and wait for exit.',
     'In ECC choose the same BAT or 7DaysToDieServer.exe with -batchmode -nographics -configfile=serverconfig.xml -dedicated. Match the XML filename if you use a copy.'
   ],links:[['Server config discussion · The Fun Pimps forum','https://community.thefunpimps.com/threads/pc-a20-the-setup-server-is-missing-somefile-xml-xml-files.25852/'],
     ['Launch and shutdown example · community','https://community.thefunpimps.com/threads/botman-server-manager-official-support-thread.17793/']]},
   pw:{steps:[
     'Run PalServer.exe from the PalServer folder once. Wait for startup so Pal\\Saved\\Config\\WindowsServer is created. If you already have admin access, use /Save then /Shutdown 10 Setup in game. For a fresh console launch, use Ctrl+C in the server window and wait for exit.',
     'While stopped, back up any existing Pal\\Saved\\Config\\WindowsServer\\PalWorldSettings.ini. If missing or empty, copy DefaultPalWorldSettings.ini from the server root into WindowsServer and rename the copy PalWorldSettings.ini. Keep an existing configured file intact.',
     'Edit the active copy. Set ServerName and a private AdminPassword. In ECC choose the folder containing PalServer.exe and the active settings file. After starting, use /AdminPassword with your password in game to unlock admin commands.'
   ],links:[['Palworld installation','https://docs.palworldgame.com/getting-started/deploy-dedicated-server/'],
     ['Configuration','https://docs.palworldgame.com/settings-and-operation/configuration/'],['Admin commands','https://docs.palworldgame.com/settings-and-operation/commands/']]},
   sf:{steps:[
     'Run FactoryServer.exe from the installed folder. Open Satisfactory on a player PC. In Server Manager choose Add Server, enter the server address and game port, then claim the new server and set an admin password.',
     'Use the Server Manager console command quit and wait for the server to exit. Some INI files only appear after the first clean shutdown.',
     'Check FactoryGame\\Saved\\Config\\WindowsServer under the installation folder for Game.ini and Engine.ini. Back up files before editing. Use FactoryServer.exe in ECC and keep the same game port. Check the reliable messaging port too (TCP 8888 by default for a single server).'
   ],links:[['Satisfactory server setup · official wiki','https://satisfactory.wiki.gg/wiki/Dedicated_servers'],
     ['Configuration files','https://satisfactory.wiki.gg/wiki/Dedicated_servers/Configuration_files']]},
   pz:{steps:[
     'Run StartServer64.bat from the server folder. Create and confirm the admin password if prompted. Wait for startup to finish, type quit into the server console and wait for the save and exit.',
     'Open %USERPROFILE%\\Zomboid\\Server under the Windows account that ran the server. With default settings, check servertest.ini and servertest_SandboxVars.lua. A custom -servername changes the filename stem.',
     'Select the folder containing StartServer64.bat in ECC. Use the same account, server name and INI so the intended world loads. Check your installed branch if your filenames differ.'
   ],links:[['Windows setup · The Indie Stone forum','https://theindiestone.com/forums/topic/20462-server-has-stopped-during-launch-normaltermination/'],
     ['Settings location · community','https://theindiestone.com/forums/topic/17983-server-settings-after-install-winsteam-enabled/']]}
 }
 function setupGuide(id){
   if(!steamGuides[id])return globalThis.eccOtherGuides[id]||{title:'Custom server',steps:[
     'Get the dedicated server package from the game publisher. Put it in its own clean folder and back up existing saves.',
     'Follow the publisher’s first-run instructions. Wait for configuration files to appear, then use the documented shutdown command and wait for exit.',
     'Select the server folder and launcher in ECC. Match its arguments, config path and game port before starting.'
   ],links:[]}
   const [title]=steamServerFiles[id]
   return {title,links:steamGuides[id].links,steps:[
     'Choose a Steam library with space for a clean, separate server installation. Back up any existing world and settings first.',
     'Open Steam → Library. In the library filter enable Tools. Search for “'+title+'”, select that entry and click Install. Choose the library and let the download finish.',
     'For ECC setup, skip Steam’s Play button. Right-click the dedicated server → Manage → Browse local files. Keep this folder open and run the server from here so you can confirm which launcher and settings ECC should use.',
     ...steamGuides[id].steps,
     'Wait for the first run to stop completely before starting from ECC. Choose this same server folder below. After creation, review the offline result. For a managed BAT, use Server Manager → Launcher → Apply managed copy or Restore original. Verify again and resolve blockers before Server Control → Start. Check Live Logs for readiness, join using the game IP and port from a matching client, then confirm that Players changes when you join and leave.'
   ]}
 }
 function showGuide(parent,expanded){
   const guide=setupGuide(d.id),panel=document.createElement('details')
   panel.className='wide setupGuide'
   panel.open=expanded
   const title=document.createElement('summary')
   title.textContent='Setup guide · '+guide.title
   const list=document.createElement('ol')
   for(const step of guide.steps){
     const li=document.createElement('li')
     li.textContent=step
     list.append(li)
   }
   const controls=document.createElement('div'),progress=document.createElement('strong')
   controls.className='guideSteps'
   progress.setAttribute('role','status')
   const buttons=['Walk me through it','Previous step','Next step'].map(label=>{
     const b=document.createElement('button')
     b.type='button';b.textContent=label
     controls.append(b)
     return b
   })
   controls.append(progress)
   const [mode,prev,next]=buttons
   let step=-1
   function move(position){
     const start=performance.now()
     const report=(level,message)=>window.eccDiagnostic?.(level,'Profiles',message,performance.now()-start)
     if(position>=0)report('DEBUG','Showing a dedicated server setup step.')
     try{
       step=position;guideProgress.set(d.id,position)
       const all=step<0
       mode.textContent=all?'Walk me through it':'Show all steps'
       prev.hidden=next.hidden=all
       prev.disabled=step<=0
       next.textContent=step===guide.steps.length-1?'Finish guide':'Next step'
       progress.textContent=all?'':('Step '+(step+1)+' of '+guide.steps.length)
       Array.from(list.children).forEach((li,i)=>{li.hidden=!all&&i!==step;li.value=i+1})
       if(!all)report('CONTEXT','Showing installation guidance only. No files or settings changed.')
     }catch(err){report('ERROR','Could not display the installation step.');throw err}
     finally{if(position>=0)report('PERF','Rendered setup step.')}
   }
   mode.onclick=()=>move(step<0?0:-1)
   prev.onclick=()=>move(Math.max(0,step-1))
   next.onclick=()=>{
     if(step<guide.steps.length-1)return move(step+1)
     move(-1);panel.open=false;title.focus()
   }
   move(guideProgress.get(d.id)??-1)
   panel.append(title,controls,list)
   if(guide.links?.length){
     const sources=document.createElement('details'),summary=document.createElement('summary')
     summary.textContent='References · copy a link into your browser'
     sources.append(summary)
     for(const [label,url] of guide.links){
       const row=document.createElement('label'),field=document.createElement('input')
       row.textContent=label
       field.readOnly=true
       field.value=url
       field.onfocus=()=>field.select()
       row.append(field)
       sources.append(row)
     }
     panel.append(sources)
   }
   parent.append(panel)
 }
 function render(n){
   // A route, template or credential change replaces the focused control.
   const redraw=w.open&&n===step, active=document.activeElement
   const scroll=redraw?q('form').scrollTop:0
   const group=redraw?active.closest('.wGames,.guideSteps'):null
   if(n<=3)clearSecret()
   window.eccDiagnostic?.('CONTEXT','Profiles','Profile wizard step '+(n+1))
   step=n
   w.innerHTML=`<div class="wTop"><h2 id="wizardTitle">${icon('Profiles')} Create profile</h2><i></i>${nativeProfiles?'Local server profiles':'Desktop preview · Session only'}<button type="button" aria-label="Close">×</button></div>
    <div class="wBody"><aside></aside><form id="setupForm"></form></div>
    <div class="wBottom"><button type="button" id="prev">Back</button><output role="alert"></output><button type="submit" form="setupForm" class="primary">${n===5?'Create profile':'Next →'}</button></div>`
   if(n>0)unfinished=true
   q('.wTop button').onclick=requestClose
   const f=q('form'), side=q('aside'),error=q('output')
   const add=(tag,t,parent=f)=>{const el=document.createElement(tag);el.textContent=t;parent.append(el);return el}
   const note=t=>add('small',t)
   const btn=(t,fn,parent=f)=>{const b=add('button',t,parent);b.type='button';b.onclick=fn;return b}
   const field=(key,label,type='text',min,max)=>{
     const l=add('label',label),options=Array.isArray(type)
     const el=add(options?'select':'input','',l)
     el.name=key
     if(options)type.forEach(v=>el.add(new Option(v,v)))
     else el.type=type
     if(type==='checkbox'){l.className='toggle';el.checked=d[key]}
     else{
       el.value=d[key]
       el.required=!['args','config','ram'].includes(key)
       if(min!==undefined){el.min=min;el.max=max}
     }
     el.oninput=()=>{
       d[key]=type==='checkbox'?el.checked:type==='number'&&el.value!==''?Number(el.value):el.value
       if(nativeProfiles&&key==='executable')d.overrideExecutable=true
       if(nativeProfiles&&key==='args')d.overrideArgs=true
       error.textContent=''
     }
     return el
   }
   const num=(k,t,a=1,b=65535)=>field(k,t,'number',a,b)
   const check=(k,t)=>field(k,t,'checkbox')
   q('#prev').hidden=n<=0
   q('#prev').onclick=()=>render(n-1)
   steps.forEach((t,j)=>{const b=btn(`${j<n?'✓':j+1}   ${t}`,()=>render(j),side);b.disabled=j>n;b.setAttribute('aria-current',String(n===j))})
   add('h3',steps[n])
   if(n===0){
     if(scan?.problem)error.textContent=scan.problem+' Clear detection or choose the server folder to continue.'
     note('ECC runs dedicated servers. Choose the server files separately from the game you play.')
     const routes=add('div','');routes.className='wide guideSteps'
     for(const [key,label] of [['install','Install dedicated server'],['connect','Connect existing server'],['custom','Custom server setup']]){
       const route=btn(label,()=>{
         setupRoute=key;const reset=!!scan;scan=null
         if(reset||key==='custom'||d.id==='custom')choose(key==='custom'?games.at(-1):d.id==='custom'?games[0]:games.find(g=>g.id===d.id))
         window.eccDiagnostic?.('CONTEXT','Profiles','Selected '+label+'. No files were changed.')
         render(0)
       },routes)
       route.setAttribute('aria-pressed',String(setupRoute===key))
     }
     note(setupRoute==='connect'?'Back up the world and configs first. Select one active installation folder. Check the suggested paths before saving.':setupRoute==='custom'?'Choose a server executable or startup script and confirm its working folder.':'Choose a game below. Follow its setup guide in a clean server folder, then select the installed files.')
     showGuide(f,false)
     const picker=add('input','')
     picker.type='file';picker.webkitdirectory=true;picker.hidden=true
     btn('Detect from server folder',()=>{setupRoute='connect';picker.click()})
     add('span',scan?`Folder · ${scan.folder}`:'Or select a template below')
     picker.onchange=()=>{
       if(!picker.files.length)return;const began=performance.now();window.eccDiagnostic?.('DEBUG','Profiles','Checking selected server filenames for a matching launcher.')
       try{scan=detectServer(picker.files)}catch(error){window.eccDiagnostic?.('CONTEXT','Profiles','The folder scan stopped before a new suggestion was available. No files were changed.');window.eccDiagnostic?.('ERROR','Profiles','Could not inspect the selected filenames. Check folder access and select Detect from server folder again.');throw error}finally{window.eccDiagnostic?.('PERF','Profiles','Server folder filename check',performance.now()-began)}
       choose(games.find(g=>g.id===scan.id)||games.at(-1));window.eccDiagnostic?.('CONTEXT','Profiles',scan.problem?'ECC could not safely select a dedicated server.':scan.launcher?'ECC suggested a server launcher. Confirm its full path before creating the profile.':'No server launcher was selected. Review the template and choose the launch file.');if(scan.problem)window.eccDiagnostic?.('ERROR','Profiles',scan.problem+' Clear detection and select the dedicated server folder.')
       render(0)
     }
     const grid=add('div','');grid.className='wGames'
     for(const g of games){
       const b=btn(g.name,()=>{if(d.id!==g.id){if(g.id==='custom')setupRoute='custom';else if(setupRoute==='custom')setupRoute='install';scan=null;choose(g);unfinished=true}render(0)},grid)
       b.insertAdjacentHTML('afterbegin',icon(g.id==='custom'?'manager':g.id))
       b.setAttribute('aria-pressed',String(d.id===g.id))
     }
     note(scan?'Filename suggestions only. Confirm the full folder path and launch file next.':'Detection checks local filenames. No files are uploaded or changed.')
     if(scan)btn('Clear detection',()=>{scan=null;choose(games[0]);render(0)})
   }
   if(n===1){
     showGuide(f,true)
     field('profile','Profile name').maxLength=28
     const prefix=field('prefix','Unique prefix')
     prefix.pattern='[A-Za-z0-9]{1,12}';prefix.maxLength=12
     const folder=field('directory','Server folder')
     if(nativeProfiles){
       folder.placeholder='Full path to the server folder'
       folder.pattern=String.raw`[a-zA-Z]:[\\\/].+`
       folder.dataset.tip='Enter the full path to an existing local server folder.'
       btn('Browse folder…',event=>window.browseProfileFolder(event.currentTarget,folder,message=>{error.textContent=message}))
     }
     field('config','Config path · optional')
     num('port','Game port');num('capacity','Player limit',1,9999)
     note('Use a separate installation and free ports for servers that run together.')
   }
   if(n===2){
     showGuide(f,false)
     const mode=field('launch','Launch mode',['Managed copy','Original','Manual'])
     const file=field('executable','Launch file')
     const source=add('strong','')
     source.className='wide'
     source.setAttribute('role','status')
     const explanation=note('')
     explanation.className='wide'
     const args=field('args','Launch arguments')
     window.launchReference(d.id,f)
     args.parentElement.className='wide'
     const showSource=()=>{
       const problem=clientLaunchProblem(d.executable)
       file.setCustomValidity(problem)
       error.textContent=problem
       const [kind,label,detail]=wizardLaunchSource(d)
       const proposed=nativeProfiles&&d.id!=='custom'&&!d.overrideExecutable
       const text=(proposed?'Suggested · ':'')+kind
       if(source.textContent===text)return
       source.textContent=text
       explanation.textContent=detail
       args.parentElement.firstChild.textContent=label
       window.eccDiagnostic?.('DEBUG','Profiles','Launcher selection in Create Profile. '+text)
     }
     file.addEventListener('input',showSource)
     mode.addEventListener('input',showSource)
     showSource()
     if(nativeProfiles)btn('Insert path…',event=>window.insertLaunchPath(event.currentTarget,args,d.directory,message=>{error.textContent=message}))
     if(nativeProfiles&&d.id!=='custom')note('ECC detects the launcher and arguments at creation unless you edit those fields. Verify detected values in Server Manager before starting.')
     num('ram','RAM limit · GiB (optional)',1,512)
     field('priority','Process priority',priorities)
     check('boot','Start with ECC')
     if(!nativeProfiles)note('This preview does not copy scripts or start processes.')
     if(nativeProfiles)note('Launch arguments are saved in the profile. Do not enter passwords or tokens.')
   }
   if(n===3){
     field('protocol','Command protocol',protos).onchange=e=>{d.protocol=e.target.value;d.credential='';credentialMode='defer';render(n)}
     if(hasSecret(d.protocol)){
       field('address','Host address');num('remote','Command port')
       if(!nativeProfiles)btn(d.credential?'✓ Clear demo credential':'Set demo credential',()=>{d.credential=d.credential?'':d.protocol;render(n)})
       if(nativeProfiles){
         const mode=add('select','',add('label','Credential setup'))
         mode.name='credentialMode'
         mode.add(new Option('Configure later','defer'))
         mode.add(new Option('Set a new credential','apply'))
         mode.add(new Option('Import from server config','rescan'))
         mode.value=credentialMode
         mode.onchange=()=>{credentialMode=mode.value;render(n)}
         if(credentialMode==='apply'){
           const input=add('input','',add('label',d.protocol==='HTTPS API'?'API token':'Password or API key'))
           Object.assign(input,{name:'serverCredential',type:'password',required:true,maxLength:2048,autocomplete:'new-password'})
           note('Stop the server before creating this profile. ECC saves your credential locally and updates supported game configs. Keep profiles, backups and configs private.')
         }else if(credentialMode==='rescan'){
           note('Import the credential and port from a supported server config. This replaces the command port entered above.')
         }
       }else check('readback','Read settings from config')
       check('waiting','Generate config on first launch')
       note(nativeProfiles?'Missing config? Follow the first-run steps in Server details. Once the server is stopped, use Server Manager → Credentials to apply or import. ECC does not retain a pending password.':'For first launch, return to Server Manager after the game generates its config. Credentials are simulated. Never enter real passwords.')
     }else note(d.protocol==='Console'?'Commands use the server console.':'Remote commands are disabled.')
   }
   if(n===4){
     check('useIntervals','Override global intervals')
     num('restartDelay','Restart delay (sec)',0,300)
     num('idleFirst','No joins after start (min)',0,10080)
     num('idleEmpty','Empty after last departure (min)',0,10080)
     note('Zero disables idle shutdown. Global automation switches control scheduled saves and restarts.')
     check('auto','Automatic restart');check('drain','Wait for players')
     num('restart','Restart every (min)',1,2147483647);num('warning','Warning (min)',0,1440)
     num('save','Save every (min)',1,2147483647);num('retries','Retry limit',0,50)
     check('backup','Back up before restart');check('monitor','Enable monitoring')
     num('poll','Sample interval (sec)',1,300);num('cpu','CPU alert (%)',1,100);num('memory','RAM alert (%)',1,100)
   }
   if(n===5){
     const auth=hasSecret(d.protocol)
     const credentialSummary=nativeProfiles?{defer:'Configure later',apply:'Apply new credential',rescan:'Import credential and port'}[credentialMode]:d.credential?'Demo credential set':'Credential pending'
     for(const [i,line] of [
       games.find(g=>g.id===d.id).name,
       `${d.profile} [${d.prefix}] · ${d.capacity} players · Port ${d.port} · ${d.directory} ${d.config}`,
       `${nativeProfiles&&d.id!=='custom'&&!d.overrideExecutable?'Suggested · ':''}${wizardLaunchSource(d)[0]} · ${d.executable} · ${nativeProfiles&&d.id!=='custom'&&!d.overrideArgs?'Detect arguments':d.args?.trim()?'Profile arguments set':'No profile arguments'}`,
       d.protocol+(auth?` · ${d.address}:${d.remote} · ${credentialSummary}`:''),
       (['vh','sf'].includes(d.id)?'Game-managed saves':window.eccPreferences?.AutoSaveEnabled?
         'Save every '+(d.useIntervals?d.save:window.eccPreferences.AutoSaveIntervalMinutes)+' min':'Automatic saves off')+
         (d.auto&&window.eccPreferences?.ScheduledRestartEnabled?' · Restart every '+(d.useIntervals?d.restart:window.eccPreferences.ScheduledRestartHours*60)+' min':' · Interval restarts off')+
         (d.auto&&d.retries?' · Crash recovery after '+d.restartDelay+' sec':' · Crash recovery off')
     ].entries())btn('Review · '+line,()=>render(i)).className='wide'
     if(auth&&nativeProfiles&&credentialMode!=='defer')note('ECC creates the profile first. If credential setup fails, the profile remains available in Server Manager.')
     else if(d.waiting||auth&&!d.credential)note('Pending connection setup. Finish in Server Manager before using remote commands.')
     if(profiles.some(p=>p.setup?.port===d.port||!p.setup&&previewProfileDefaults(p.id,p.prefix,p.profile,p.capacity).port===d.port))note('Another profile uses this game port. Change it before running both on the same address.')
     note(nativeProfiles?'ECC saves locally and checks the files offline. For a managed BAT, open Server Manager → Launcher and Apply managed copy or Restore original before starting.':'Validated setup fields only. Files, ports and connectivity are untested. The new server starts offline and lasts for this preview session.')
   }
   if(w.open){
     const selected=group?.classList.contains('wGames')?'.wGames':'.guideSteps'
     const restore=redraw&&(group?q(selected+' [aria-pressed=true]'):active.name&&f.elements.namedItem(active.name))
     if(restore)f.scrollTop=scroll
     const target=restore||q('aside [aria-current=true]')
     target.focus()
     if(document.activeElement!==target){const heading=q('h3');heading.tabIndex=-1;heading.focus()}
   }
   f.onsubmit=async e=>{
     e.preventDefault()
     if(w.hasAttribute('aria-busy'))return
     if(issues.length)return error.textContent='Review profile file issues in Profiles before continuing.'
     if(n===0&&scan?.problem)return error.textContent=scan.problem+' Clear detection or choose the server folder to continue.'
     if(n>=2&&clientLaunchProblem(d.executable))return error.textContent=clientLaunchProblem(d.executable)
     if(n===1){
       d.prefix=d.prefix.toUpperCase()
       if(profiles.some(p=>p.prefix===d.prefix))return error.textContent='That prefix is in use.'
     }
     if([...f.querySelectorAll('input[required]')].some(el=>!el.value.trim()))return error.textContent='Fill in required fields.'
     if(n===3&&nativeProfiles&&hasSecret(d.protocol)){
       d.readback=credentialMode==='rescan'
       if(credentialMode==='apply'){
         const input=f.elements.serverCredential
         if(input.value.trim()!==input.value)return error.textContent='Remove leading or trailing whitespace from the credential.'
         pendingSecret=input.value
         input.value=''
       }
     }
     if(n===4&&d.auto&&d.warning>=d.restart)return error.textContent='Warning must be shorter than the restart interval.'
     if(nativeProfiles&&!window.eccLan&&(n===1||(n===2&&/\.bat$/i.test(d.executable)))){
       w.setAttribute('aria-busy','true')
       const {id,directory}=d
       w.inert=true
       error.textContent='Checking the server folder and launch file…'
       try{await request('profiles.checklauncher',{id,directory,executable:n===2?d.executable:''})}
       catch(err){error.textContent=err.message;return}
       finally{w.inert=false;w.removeAttribute('aria-busy')}
     }
     if(n<5)return render(n+1)
     try{
       if(nativeProfiles){
         const setup=hasSecret(d.protocol)&&credentialMode!=='defer'
         if(setup&&credentialMode==='apply'&&!pendingSecret)return render(3)
         w.setAttribute('aria-busy','true')
         w.oncancel=event=>event.preventDefault()
         q('[type=submit]').disabled=true
         for(const button of w.querySelectorAll('button:enabled'))button.inert=true
         error.textContent='Saving profile…'
         const {credential,...profile}=d
         const saved=await request('profiles.create',profile)
         unfinished=false
         const p=fromStore(saved.profile,false)
         let problem,launcherIssue
         if(setup){
           error.textContent='Profile saved. Checking credentials…'
           try{
             const task=window.profileMaintenance(p,'credentials',credentialMode,pendingSecret)
             clearSecret()
             const result=await task
             for(const key of ['remote','waiting'])p.editor.s[key]=p.setup[key]
             if(result.status!=='ready')problem=result.message
           }catch(err){problem=err.message||'Credential setup failed. Reload profiles and rescan.'}
         }
         // Saving succeeded. A failed check must never invite a second create.
         error.textContent='Profile saved. Checking server files…'
         const began=performance.now()
         window.eccDiagnostic?.('DEBUG','Profiles','Checking the saved profile offline before first launch.')
         try{
           const detail=await window.profileMaintenance(p,'verify','offline')
           if(!detail?.severity)throw Error('No verification result.')
           checks.set(p,{revision:p.setup.revision,detail,time:new Date().toLocaleTimeString(),checkedAt:performance.now()})
           launcherIssue=detail.findings?.find(item=>item.action==='launcher'&&item.severity==='blocked')?.message
           record('Profile saved · Offline check '+detail.severity+'. '+(detail.message||'No connection tested.'),detail.severity==='ready'?'INFO':'WARN',p.name)
           window.eccDiagnostic?.('CONTEXT','Profiles','Saved profile checked offline. Game readiness still requires a start.')
         }catch{
           launcherIssue='File check incomplete. Open Profiles → Verify before starting. Your profile is already saved.'
           window.eccDiagnostic?.('ERROR','Profiles',launcherIssue)
         }finally{window.eccDiagnostic?.('PERF','Profiles','Saved profile verification',performance.now()-began)}
         if(problem||launcherIssue){
             record('Profile saved. Review outstanding setup in Server Manager.','WARN',p.name)
             f.replaceChildren()
             side.replaceChildren()
             q('#prev').hidden=true
             q('[type=submit]').hidden=true
             f.onsubmit=e=>e.preventDefault()
             error.textContent=''
             add('h3','Profile saved · '+p.prefix).dataset.credentialRecovery=''
             if(launcherIssue)note(launcherIssue)
             if(launcherIssue&&p.setup.launch==='Managed copy'&&/\.bat$/i.test(p.setup.executable))note('In Server Manager → Launcher, review the source and Apply managed copy or Restore original. Verify again before starting.')
             if(problem)note(problem)
             if(problem)note('Use Server Manager → Credentials to check setup. Do not create this profile again.')
             btn('Open Server Manager',()=>{w.close();switchDesktop(p);bringTool('Server Manager')})
             btn('Done',()=>w.close())
             return
         }
       }else window.registerPreviewProfile(d)
       w.close()
     }catch(err){
       error.textContent=err.message
       if(nativeProfiles)record('Profile creation failed. '+err.message,'ERROR','Program')
     }finally{
       clearSecret()
       w.oncancel=null
       q('[type=submit]').disabled=false
       w.removeAttribute('aria-busy')
       for(const button of w.querySelectorAll('button[inert]'))button.inert=false
     }
   }
 }
 window.openProfileWizard=(create=false)=>{if(w.open)return;if(window.eccLan||!create||issues.length)return showProfiles();unfinished=false;scan=null;setupRoute='install';choose(games[0]);render(0);fit();w.showModal()}
 addProfile.onclick=()=>window.openProfileWizard(true)
 // Let the browser measure one unopened view at a time, only while the
 // dashboard is idle. Keep the hidden flag set so no health checks, chart
 // paints, focus changes or navigation are triggered by preparation.
 function prepareViews(loaded){
   if(!loaded||!window.requestIdleCallback)return
   const pending=[['Performance',perfPage,()=>window.eccPerformance.prepareHost(perfPage)]]
   if(!window.eccLan&&profiles.length>0&&profiles.length<=12)
     pending.unshift(['Profiles',page,()=>{
       if(issues.length||refreshing||checking)return false
       mountLibrary(false,true)
       return true
     }])
   let waits=0
   function next(){
     if(pending.length)requestIdleCallback(idle=>{
       if(document.hidden||dashboard.hidden||!window.eccProfilesLoaded)return
       if(idle.timeRemaining()<5){if(++waits<12)next();return}
       const [area,target,prepare]=pending.shift()
       if(!target.hidden||target.childElementCount){next();return}
       const start=performance.now()
       try{
         window.eccDiagnostic?.('DEBUG',area,'Checking whether the dashboard can prepare this view while idle.')
         if(!prepare())return
         target.dataset.measureView=''
         window.eccDiagnostic?.('CONTEXT',area,'Measuring hidden controls to reduce the first navigation delay.')
       }catch{
         if(target===page){preparedLibrary=false;rows=[];page.replaceChildren()}
         window.eccDiagnostic?.('CONTEXT',area,'ECC discarded the unfinished view and kept the dashboard open. No server action was requested.')
         window.eccDiagnostic?.('ERROR',area,target===page?
           'Could not prepare the profile rows before first use. Open Profiles to rebuild the list and start file checks.':
           'Could not prepare the host charts before first use. Open Performance to rebuild them from the latest sample.')
       }finally{
         window.eccDiagnostic?.('PERF',area,'Idle control preparation time.',performance.now()-start)
         requestAnimationFrame(()=>requestAnimationFrame(()=>{
           delete target.dataset.measureView
           next()
         }))
       }
     })
   }
   requestAnimationFrame(()=>requestAnimationFrame(next))
 }
 if(nativeProfiles){
   window.eccProfilesReady=loadProfiles()
   window.eccProfilesReady.then(prepareViews)
 }
})()

;globalThis.eccScriptTrace?.('finish','wizard.js');
