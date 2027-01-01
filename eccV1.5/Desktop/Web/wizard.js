'use strict';
;globalThis.eccScriptTrace?.('start','wizard.js');
window.eccFieldHelp?.register('profile',{
  guideFolder:{purpose:'Browse to the dedicated server folder on this PC.',rule:'Use a full path on a fixed drive. Avoid links and backup folders.',blank:'Choose a folder before checking.',default:'None',example:'D:\\Servers\\Survival',effect:'ECC checks permissions without creating files or changing the folder.',source:'Desktop/ProfileBridge.ps1 · Inspect-Setup'},
  guideSpace:{purpose:'Add room for saves and backups to the provider’s remaining space requirement.',rule:'Optional positive GiB, including decimals.',blank:'Blank leaves capacity unverified.',default:'No target',example:'12.5',effect:'ECC compares the target with available space during the folder check.',source:'Desktop/Web/wizard.js · spaceProblem, Desktop/ProfileBridge.ps1 · Inspect-Setup'},
  setupRoute:{purpose:'Choose how you are setting up a dedicated server.',rule:'Choose Install, Connect or Custom.',blank:'Keep Install if starting from scratch.',example:'Connect',default:'Install',effect:'No files change.',source:'Desktop/Web/wizard.js · render'},
  id:{purpose:'Match the installed server to a template.',rule:'Choose one game or Custom.',blank:'Keep the selected game.',example:'Minecraft',default:'First template',effect:'Changing games resets the draft.',source:'Desktop/Web/wizard.js · render'},
  detectFolder:{purpose:'Pick the dedicated server folder for filename suggestions.',rule:'Optional local folder.',blank:'Skip to choose a template.',example:'D:\\Servers\\Survival',default:'None',effect:'No files change.',source:'Desktop/Web/wizard.js · render'},
  profile:{purpose:'Name this server so you can recognize it in ECC.',rule:'Required, unique, 1–28 characters. Avoid brackets and Windows device names.',blank:'Cannot be blank.',example:'Friday Survival',default:'Game name',effect:'Label changes on save.',source:'Desktop/ProfileBridge.ps1 · CreateProfile'},
  prefix:{purpose:'Identify this profile in logs and commands.',rule:'Required, unique, 1–12 letters A–Z or digits. ECC uses uppercase.',blank:'Cannot be blank.',example:'MC2',default:'Next free game ID',effect:'Saved with the profile.',source:'Desktop/ProfileBridge.ps1 · CreateProfile'},
  directory:{purpose:'Select the folder that contains your dedicated server files.',rule:'Required local fixed drive path. No drive root, %, links or junctions.',blank:'Choose an existing folder.',example:'D:\\Servers\\Survival',default:'None',effect:'Used at next start.',source:'Desktop/ProfileBridge.ps1 · CreateProfile'},
  config:{purpose:'Point ECC to the settings file the server actually loads.',rule:'Optional local file path, absolute or relative to the server folder.',blank:'Blank leaves no manual config root.',example:'server.properties',default:'Automatic',effect:'ECC uses the parent folder on save.',source:'Desktop/ProfileBridge.ps1 · CreateProfile'},
  port:{purpose:'Match the player connection port in the game config.',rule:'Required integer, 1–65535.',blank:'Cannot be blank.',example:'25565',default:'Game preset',effect:'Restart after changing the game config.',source:'Desktop/ProfileBridge.ps1 · CreateProfile',depends:'Use separate ports for simultaneous servers on the same address.'},
  capacity:{purpose:'Match the player limit in the game config for ECC’s player display.',rule:'Required integer, 1–9999 players.',blank:'Cannot be blank.',example:'16',default:'Game preset',effect:'Restart after changing the game limit.',source:'Desktop/ProfileBridge.ps1 · CreateProfile'},
  launch:{purpose:'Choose how ECC handles a BAT startup script.',rule:'Choose Managed copy, Original or Manual.',blank:'Keep a selection.',example:'Managed copy',default:'Managed copy',effect:'Apply a managed copy in Launcher before starting.',source:'Desktop/ProfileBridge.ps1 · CreateProfile',depends:'Original and Manual leave the script in charge.'},
  executable:{purpose:'Find the dedicated server launcher in its installation folder.',rule:'Required launch filename or path, up to 4096 characters.',blank:'Cannot be blank.',example:'server.jar',default:'Game preset',effect:'Used at next start.',source:'Modules/ProfileManager.psm1 · Assert-EccDesktopServerFiles',depends:'Choose the server rather than the player client.'},
  args:{purpose:'Copy launch switches from the server guide. Never include secrets.',rule:'Optional single line, up to 4096 characters.',blank:'Clearing editable arguments removes them.',example:'nogui',default:'Game preset',effect:'Next start. Reapply managed BAT changes first.',source:'Desktop/ProfileBridge.ps1 · CreateProfile',depends:'Hidden arguments stay unchanged.'},
  ram:{purpose:'Set a heap ceiling for supported launchers. Leave room for Windows.',rule:'Optional whole GiB, 1–512.',blank:'Blank removes the profile maximum.',example:'8 GiB',default:'Game preset',effect:'Next start. Reapply managed BAT changes first.',source:'Desktop/ProfileBridge.ps1 · CreateProfile',depends:'Must cover the minimum heap. Original scripts control their own memory.'},
  priority:{purpose:'Choose how Windows shares CPU time. Normal is a safe starting point.',rule:'Choose Default, Idle, Below normal, Normal, Above normal, High or Realtime.',blank:'Keep a selection.',example:'Normal',default:'Game or global preset',effect:'Next launch unless applied separately.',source:'Desktop/ProfileBridge.ps1 · CreateProfile',depends:'High and Realtime can make other apps unresponsive.'},
  boot:{purpose:'Record whether you want this server to start with ECC.',rule:'Optional switch.',blank:'Off requests manual starts.',example:'Off',default:'Off',effect:'Saved preference. Confirm startup in Server Control.',source:'Desktop/ProfileBridge.ps1 · CreateProfile'},
  protocol:{purpose:'Match the command method enabled in the server config.',rule:'Choose Console, RCON, Telnet, REST, HTTPS API or Disabled.',blank:'Choose Disabled to skip commands.',example:'RCON',default:'Game preset',effect:'Restart after changing the game config.',source:'Desktop/ProfileBridge.ps1 · CreateProfile',depends:'Only remote methods need an address and command port.'},
  address:{purpose:'Enter the command host. Use loopback for a server on this PC.',rule:'Required for remote commands. Host or IP only, no URL, path or credentials.',blank:'Cannot be blank for a remote method.',example:'127.0.0.1',default:'127.0.0.1',effect:'Used for the next connection.',source:'Desktop/ProfileBridge.ps1 · CreateProfile'},
  remote:{purpose:'Copy the command listener port from the server config.',rule:'Required for remote commands, integer 1–65535.',blank:'Unused for Console or Disabled.',example:'25575',default:'Game preset',effect:'Restart after changing the server port.',source:'Desktop/ProfileBridge.ps1 · CreateProfile',depends:'Import can replace this value.'},
  credentialMode:{purpose:'Choose how ECC gets command access.',rule:'Choose later, set a new credential or import one.',blank:'Later skips credential setup.',example:'Configure later',default:'Configure later',effect:'Stop the server before applying changes.',source:'Desktop/Credentials.ps1 · Invoke-DesktopCredentials',depends:'Import needs a supported config and reads its port.'},
  serverCredential:{purpose:'Use a dedicated password or token for the selected command method.',rule:'Required when setting a credential, 1–2048 characters. No controls or outer spaces.',blank:'Blank cannot replace an existing credential.',example:'A new private password',default:'None',effect:'Restart after changing server credentials.',source:'Desktop/Credentials.ps1 · Assert-CredentialValue',depends:'Protect the profile, game config and backups.'},
  demoCredential:{purpose:'Simulate command access for this preview.',rule:'Optional demo switch.',blank:'Leave off for pending setup.',example:'Off',default:'Off',effect:'Preview only. Never enter real credentials.',source:'Desktop/Web/wizard.js · render'},
  readback:{purpose:'Record whether to read connection settings from the game config.',rule:'Optional switch.',blank:'Off keeps manual values.',example:'On',default:'On in preview',effect:'Use Rescan to import supported values.',source:'Desktop/Credentials.ps1 · Invoke-DesktopCredentials'},
  waiting:{purpose:'Flag a missing configuration until the server generates it.',rule:'Optional switch.',blank:'Off skips this reminder.',example:'On for a new server',default:'Off',effect:'Start and stop once, then verify and rescan.',source:'Desktop/ProfileBridge.ps1 · CreateProfile',depends:'The server creates its files on first launch.'},
  useIntervals:{purpose:'Choose the source of save, restart and warning times.',rule:'Optional switch.',blank:'Off uses inherited timing.',example:'On',default:'Off',effect:'Used by the next server session.',source:'Desktop/RoutinePolicy.ps1 · Invoke-DesktopRoutine',depends:'Global switches still control automatic saves and restarts.'},
  restartDelay:{purpose:'Give files time to close before crash recovery.',rule:'Required whole seconds, 0–300.',blank:'Use 0 for no configured delay.',example:'10 seconds',default:'10 seconds',effect:'Next recovery attempt.',source:'Desktop/CrashPolicy.ps1 · Set-DesktopCrashExit',depends:'Automatic restart and retries must be enabled.'},
  idleFirst:{purpose:'Allow time for the first player to join before stopping an empty server.',rule:'Required whole minutes, 0–10080.',blank:'Use 0 to disable.',example:'30 minutes',default:'0',effect:'Next server session.',source:'Desktop/PlayerPolicy.ps1 · Invoke-DesktopPlayerPolicy',depends:'Requires a confirmed empty roster.'},
  idleEmpty:{purpose:'Keep the server open briefly after the last player leaves.',rule:'Required whole minutes, 0–10080.',blank:'Use 0 to disable.',example:'15 minutes',default:'0',effect:'Next server session.',source:'Desktop/PlayerPolicy.ps1 · Invoke-DesktopPlayerPolicy',depends:'Requires a confirmed empty roster.'},
  auto:{purpose:'Allow recovery after a crash and scheduled interval restarts.',rule:'Optional switch.',blank:'Off disables both for this profile.',example:'On',default:'Game preset',effect:'Next server session.',source:'Desktop/RoutinePolicy.ps1 · Invoke-DesktopRoutine',depends:'Recovery needs retries. Interval restarts also need the global schedule.'},
  drain:{purpose:'Decide whether an interval restart can interrupt players.',rule:'Optional switch.',blank:'Off allows restarting with players online.',example:'On',default:'On',effect:'Next scheduled restart.',source:'Desktop/RoutinePolicy.ps1 · Invoke-DesktopRoutine',depends:'On waits for a fresh, confirmed empty player count.'},
  restart:{purpose:'Set how long the server runs between scheduled restarts.',rule:'Required whole minutes, 1–2147483647.',blank:'Keep a value even when inherited.',example:'360 minutes',default:'360 minutes',effect:'Next server session.',source:'Desktop/RoutinePolicy.ps1 · Invoke-DesktopRoutine',depends:'Needs interval override, automatic restart and global scheduling.'},
  warning:{purpose:'Allow time for players to leave before a scheduled restart.',rule:'Required whole minutes, 0–1440. Below the restart interval when auto is on.',blank:'Use 0 for no custom warning.',example:'5 minutes',default:'5 minutes',effect:'Next scheduled restart.',source:'Desktop/RoutinePolicy.ps1 · Invoke-DesktopRoutine',depends:'Without override, ECC uses its standard warning times.'},
  save:{purpose:'Choose how often ECC asks the game to save.',rule:'Required whole minutes, 1–2147483647.',blank:'Keep a value even when inherited.',example:'5 minutes',default:'5 minutes',effect:'Next server session.',source:'Desktop/RoutinePolicy.ps1 · Invoke-DesktopRoutine',depends:'Needs global autosave, interval override and a supported save method.'},
  retries:{purpose:'Limit automatic restarts after crashes per calendar hour.',rule:'Required integer, 0–50 attempts.',blank:'Use 0 to disable recovery.',example:'3',default:'Game preset',effect:'Next recovery cycle.',source:'Desktop/CrashPolicy.ps1 · Set-DesktopCrashExit',depends:'Only used with automatic restart.'},
  monitor:{purpose:'Record whether this profile should collect performance readings.',rule:'Optional switch.',blank:'Off clears this preference.',example:'On',default:'On',effect:'Saved preference. Confirm readings in Performance.',source:'Desktop/ProfileBridge.ps1 · CreateProfile'},
  poll:{purpose:'Choose the preferred time between performance samples.',rule:'Required whole seconds, 1–300.',blank:'Keep a value when monitoring is off.',example:'5 seconds',default:'5 seconds',effect:'Saved preference. Check actual cadence in Performance.',source:'Desktop/ProfileBridge.ps1 · CreateProfile'},
  cpu:{purpose:'Choose a CPU use level worth reviewing.',rule:'Required whole percent, 1–100.',blank:'Keep a value when monitoring is off.',example:'90%',default:'90%',effect:'Saved preference. Check CPU use in Performance.',source:'Desktop/ProfileBridge.ps1 · CreateProfile'},
  memory:{purpose:'Choose a memory use level worth reviewing.',rule:'Required whole percent, 1–100.',blank:'Keep a value when monitoring is off.',example:'90%',default:'90%',effect:'Saved preference. Check RAM use in Performance.',source:'Desktop/ProfileBridge.ps1 · CreateProfile'},
});
// Shared dashboard view. Keep the live fleet mounted so Explore restores the same rows.
function buildEccWelcome(container,run){
 const panel=document.createElement('section')
 panel.className='ecc-welcome'
 panel.hidden=true
 panel.setAttribute('aria-labelledby','welcomeTitle')
 panel.innerHTML=`<div class="wc-inner">
   <div class="wc-intro"><div><h2 id="welcomeTitle" tabindex="-1"></h2>
   <p>A dedicated server hosts the world. The game client is what you play. Choose the server files when setting up ECC.</p></div></div>
   <div class="wc-bar" hidden><p></p><button type="button" class="primary wc-resume">Resume setup</button><button type="button" class="wc-discard">Discard setup</button></div>
   <div class="wc-bar wc-lan" hidden><p>Use ECC on the server PC to install, connect or import. This browser can explore the dashboard and see assigned servers.</p></div>
   <div class="wc-grid"></div>
   <p class="wc-note">ECC saves profiles in its Profiles folder. Creating or importing a profile won’t install server software or copy a world.</p>
   <p role="status" hidden></p>
 </div>`
 const portrait=document.getElementById('shellPatch')
 if(portrait?.src){
   const image=document.createElement('img')
   image.alt=''
   image.onerror=()=>image.remove()
   image.src=portrait.src
   panel.querySelector('.wc-intro').prepend(image)
 }
 const grid=panel.querySelector('.wc-grid'),resume=panel.querySelector('.wc-resume')
 const guides=document.createElement('button')
 guides.type='button'
 guides.className='wc-guides'
 guides.textContent='Installation guides'
 guides.onclick=()=>run('guides')
 panel.querySelector('.wc-intro').append(guides)
 const status=panel.querySelector('[role=status]')
 const choices=[
   ["install","plus","Install a new dedicated server","Choose a game. Follow its guide in Steam or the publisher’s app or website, then select a separate server folder on the server PC."],
   ["connect","folder","Connect an existing dedicated server","Back up your world. Choose a game and check its server folder. ECC leaves existing files unchanged."],
   ["import","file","Import an ECC profile","Open a JSON template exported from Profiles. Review the settings and choose local files. Worlds, paths and passwords aren’t included."],
   ["explore","Dashboard","Explore the dashboard","Look around without creating a profile or starting a server. Use Add profile when you’re ready."]
 ]
 for(const [route,glyph,title,help] of choices){
   const button=document.createElement('button')
   button.className='wc-action'
   button.type='button'
   button.dataset.route=route
   button.innerHTML=ico(glyph)+'<b>'+title+'</b><small>'+help+'</small>'
   button.onclick=()=>run(route)
   grid.append(button)
 }
 panel.querySelector('.wc-discard').onclick=()=>run('discard')
 resume.onclick=()=>run('resume')
 container.append(panel)
 return {
   show({existing,lan,paused,focus=false}){
     panel.querySelector('h2').textContent=paused?'Continue setup':existing?'Add profile':'Welcome to ECC'
     panel.querySelector('.wc-lan').hidden=!lan
     panel.querySelector('.wc-bar').hidden=!paused
     panel.querySelector('.wc-bar p').textContent=paused?'Setup paused · '+paused+'. Available until ECC closes. Re-enter private details when you return.':''
     for(const b of grid.children)b.disabled=b.dataset.route!=='explore'&&!!(lan||paused)
     status.hidden=true
     container.setAttribute('data-welcome','')
     panel.hidden=false
     panel.scrollTop=0
     if(focus)(paused?resume:panel.querySelector('h2')).focus()
   },
   hide(){panel.hidden=true;container.removeAttribute('data-welcome')},
   warn(message){status.hidden=false;status.textContent=message;status.scrollIntoView({block:'nearest'})}
 }
}
// End of welcome panel
// This guide never runs a provider or a server. Authoritative checks use the
// desktop worker. The shared browser view has no access to host paths or drafts.
function buildInstallGuide(api){
 const catalog=globalThis.eccInstallGuides||{}
 const listed=['pw','vh','mc','hy','spt','fika','head','pz','sf','dz']
 const trials=['bed','terraria','rust','ase','asa']
 const provisional=game=>trials.includes(game)
 const known=game=>(listed.includes(game)||provisional(game)&&api.allowTrials?.())&&catalog[game]?.steps?.length===8
 const dialog=document.createElement('dialog')
 dialog.className='ig'
 dialog.id='installGuide'
 dialog.setAttribute('aria-labelledby','igTitle')
 dialog.innerHTML='<div class="ig-head"><h2 tabindex="-1" id="igTitle"></h2><i></i><small></small><button type="button" class="ig-close" aria-label="Close guide">×</button><div class="ig-track" aria-hidden="true"></div></div><div class="ig-scroll" tabindex="0"></div><div class="ig-foot"></div>'
 document.body.append(dialog)
 const q=s=>dialog.querySelector(s),title=q('h2'),scroll=q('.ig-scroll'),foot=q('.ig-foot')
 let game,route,step,folder,report,savedProfile,resumeAt,epoch=0,busy=false,notice,spaceGiB=''
 const make=(parent,tag,text,cls)=>{
   const el=document.createElement(tag)
   if(cls)el.className=cls
   if(text!=null)el.textContent=text
   parent.append(el)
   return el
 }
 function button(parent,label,fn,cls){
   const b=make(parent,'button',label,cls)
   b.type='button'
   b.onclick=()=>{if(!busy&&dialog.open&&b.isConnected)fn()}
   return b
 }
 function row(box,label,value){
   make(make(box,'div',label,'ig-row'),'b',value)
 }
 function art(parent,key){
   const pic=make(parent,'div',null,'ig-art')
   pic.setAttribute('aria-hidden','true')
   const id=key==='fika'||key==='head'?'spt':key
   // Reuse ECC's built-in static artwork. No provider links or image scans.
   pic.innerHTML=id==='mc'||id==='bed'?ico('Profiles'):gameArt(provisional(key)?'custom':id)
 }
 function fit(){
   if(!dialog.open)return
   const host=document.querySelector('main > section:not([hidden]):not(#metrics)')||document.querySelector('main')
   const r=host.getBoundingClientRect(),width=Math.min(1180,r.width)
   Object.assign(dialog.style,{width:width+'px',height:r.height+'px',top:r.top+'px',left:r.left+(r.width-width)/2+'px'})
 }
 const observer=new ResizeObserver(fit)
 function close(){
   if(busy)return
   ++epoch
   observer.disconnect()
   dialog.close()
   scroll.replaceChildren()
   foot.replaceChildren()
   folder=''
   report=savedProfile=null
 }
 function message(text){notice.textContent=text}
 function lock(value){
   busy=value
   dialog.setAttribute('aria-busy',String(value))
   for(const node of dialog.querySelectorAll('input,button')){
     if(value&&!node.disabled){node.disabled=true;node.dataset.waiting=''}
     else if(!value&&node.hasAttribute('data-waiting')){node.disabled=false;delete node.dataset.waiting}
   }
   // Cancel a pending read by leaving this view. Late replies are ignored.
   if(value&&!saving)q('.ig-close').disabled=false
 }
 let saving=false
 function cancelRead(){
   if(!saving){lock(false);close()}
 }
 q('.ig-close').onclick=cancelRead
 dialog.oncancel=e=>{e.preventDefault();cancelRead()}
 dialog.onkeydown=e=>{
   if(e.key==='Escape'){e.preventDefault();e.stopPropagation();if(!e.repeat)cancelRead()}
 }
 async function task(action,wait,run,done,reason,write=false){
   if(busy||!dialog.open||api.readOnly())return
   const token=epoch,log=api.trace(action)
   saving=write
   lock(true)
   message(wait)
   log('DEBUG','Requested a local guide operation.')
   try{
     const value=await run()
     if(token!==epoch||!dialog.open||api.readOnly()){
       log('CONTEXT','The guide closed or changed. Ignored the previous result.')
       return
     }
     lock(false)
     saving=false
     done(value)
     log('CONTEXT','Returned the result to the current guide.')
   }catch{
     if(token===epoch&&dialog.open)message(reason)
     log('CONTEXT','Stopped the guide operation without creating a profile.')
     log('ERROR',reason)
   }finally{
     if(token===epoch){lock(false);saving=false}
     log('PERF','Guide operation including wait time.')
   }
 }
 // The Hytale download is still an archive on step 3.
 const folderStep=()=>game==='hy'&&route==='install'?4:3
 // The provider's download size is not the required free space. Keep the
 // operator's current estimate in memory only and recheck it before creation.
 function spaceProblem(bytes,target){
   if(!Number.isFinite(bytes)||bytes<=0)return 'Free space is unavailable. Check the destination drive.'
   if(target&&bytes<Math.ceil(Number(target)*1073741824))
     return 'This drive has less than the requested '+target+' GiB free. Free more space or check another folder.'
   return ''
 }
 function inspect(done){
   if(!folder.trim()){
     message('Choose the server folder on this PC first.')
     q('.ig-path')?.setAttribute('aria-invalid','true')
     q('.ig-path')?.focus()
     return
   }
   if(spaceGiB&&(!/^\d+(?:\.\d+)?$/.test(spaceGiB)||Number(spaceGiB)<=0||!Number.isSafeInteger(Math.ceil(Number(spaceGiB)*1073741824)))){
     message('Enter a positive free-space target in GiB, for example 12.5, or leave it blank if unknown.')
     q('.ig-space')?.setAttribute('aria-invalid','true')
     q('.ig-space')?.focus()
     return
   }
   const directory=folder.trim()
   task('Check folder','Checking files, free space and write access…',
     ()=>api.inspect({id:game,route,directory}),detail=>{
       if(!detail||!['blocked','incomplete','empty','ready'].includes(detail.status))throw Error()
       report=detail
       folder=directory
       const missing=detail.status==='ready'&&detail.generated!==true&&
         (game==='pw'&&step>=6?'Complete steps 4–5 and check the active PalWorldSettings.ini again.':
          game==='mc'&&step>=3?'Check eula.txt beside the server JAR. Read the license and make your own choice before continuing.':'')
       const space=spaceProblem(detail.freeBytes,spaceGiB)
       if(detail.status==='ready'&&detail.writable&&!space&&!missing)done()
       else{
         draw()
         message((detail.status==='blocked'&&detail.message)||space||missing||detail.message||'Check the selected directory and available disk space.')
       }
     },'Folder check failed. No setup was started. Check local folder access and retry.')
 }
 function bookmark(){
   const saved=api.readOnly()?null:api.bookmark()
   return saved&&known(saved.game)&&['install','connect'].includes(saved.route)&&Number.isInteger(saved.step)&&saved.step>=1&&saved.step<=7?saved:null
 }
 function save(){
   const log=api.trace('Save guide')
   const record={game,route,step:resumeAt||step}
   const keep=bookmark()
   const reason=keep?'This replaces the previous guide bookmark. ':''
   const warning=reason+'ECC remembers the game, route and step after restart. Select the folder again to recheck it. Profile edits, private arguments and passwords are excluded.'
   scroll.replaceChildren()
   const box=make(scroll,'div',null,'ig-box')
   make(box,'h3','Save guide progress?')
   make(box,'p',warning)
   foot.replaceChildren()
   button(foot,'Return to guide',draw,'ig-back')
   statusLine()
   button(foot,'Save & exit',()=>task('Save guide','Saving guide progress…',()=>api.save(record),()=>{
     log('CONTEXT','Saved the guide position only. Recheck files on return.')
     close()
   },'Could not confirm the bookmark. Check Config folder access and retry before closing ECC.',true),'primary ig-confirm')
   scroll.scrollTop=0
   q('.ig-back').focus()
 }
 function statusLine(){
   notice=make(foot,'div','','ig-status')
   notice.setAttribute('role','status')
 }
 function select(key,position){
   if(!known(key))return
   spaceGiB=''
   game=key
   step=position
   resumeAt=0
   folder=''
   report=savedProfile=null
   draw()
 }
 function picker(){
   game=''
   step=0
   report=savedProfile=null
   folder=''
   spaceGiB=''
   resumeAt=0
   draw()
 }
 function choosePage(){
   make(scroll,'p',api.readOnly()?'Read-only guides. Use ECC on the server PC to choose folders, check files and create profiles.':
     'Choose a game. Downloads, sign-in and licenses stay with the publisher. For custom launchers or intentional shared folders, use Manual setup.','ig-intro')
   const tabs=make(scroll,'div',null,'ig-controls')
   for(const [value,label] of [['install','Install new'],['connect','Connect existing']])
     button(tabs,label,()=>{route=value;draw()}).setAttribute('aria-pressed',String(route===value))
   const saved=bookmark()
   if(saved){
     button(tabs,'Resume '+catalog[saved.game].title+' · '+saved.step+' of 8',()=>{
       route=saved.route
       game=saved.game
       step=Math.min(folderStep(),saved.step)
       resumeAt=saved.step>step?saved.step:0
       draw()
     },'primary ig-resume')
     button(tabs,'Clear bookmark',()=>task('Clear bookmark','Clearing bookmark…',()=>api.save({}),draw,
       'Could not clear the guide bookmark. Check Config folder access and retry.',true),'ig-clear')
   }
   let grid=make(scroll,'div',null,'ig-picker')
   for(const key of [...listed,...trials]){
     if(!known(key))continue
     if(key===trials[0]){
       make(scroll,'h3','Provisional setup · Local testing only')
       make(scroll,'p','These five setups still need real server and player tests. Use a separate test installation and back up existing saves.','ig-intro')
       grid=make(scroll,'div',null,'ig-picker ig-trials')
       grid.setAttribute('role','group')
       grid.setAttribute('aria-label','Provisional setup')
     }
     const b=button(grid,'',()=>select(key,route==='connect'?3:1),'ig-tile')
     b.dataset.game=key
     // The full game scenes contain many vector paths. Repainting ten scenes
     // on resize stalls the picker. Use ECC's small badges on these tiles.
     const mini=make(b,'div',null,'ig-badge')
     mini.setAttribute('aria-hidden','true')
     mini.innerHTML=key==='mc'||key==='bed'?ico('Profiles'):gameBadge(key==='fika'||key==='head'?'spt':key)||gameBadge('custom')
     make(b,'b',catalog[key].title)
     make(b,'small',(provisional(key)?'Provisional · ':'')+catalog[key].provider)
   }
   statusLine()
   if(!api.readOnly()&&api.manual)button(foot,'Manual setup',()=>{
     if(api.readOnly())return
     if(api.manual(route))close()
     else message('Finish the current setup or recheck Profiles before starting another.')
   },'ig-manual')
   button(foot,'Close',close)
 }
 function destination(box){
   const folderHelp=make(box,'p',resumeAt?'Resuming step '+resumeAt+'. Select the folder again. ECC will recheck the files before continuing.':'')
   const label=make(box,'label','Server folder on this PC')
   label.htmlFor='igFolder'
   const group=make(box,'div',null,'ig-folder')
   const input=make(group,'input',null,'ig-path')
   input.id='igFolder'
   input.autocomplete='off'
   input.placeholder='Full server folder path'
   input.value=folder
   input.required=true
   if(!window.eccFieldHelp?.(input,'guideFolder',{host:folderHelp}))
     folderHelp.append(' Select a local server folder. ECC checks existing files, permissions and free space without writing to this folder.')
   input.oninput=()=>{
     input.removeAttribute('aria-invalid')
     folder=input.value
     report=null
     q('.ig-result')?.remove()
     message('Check the new folder before continuing.')
   }
   button(group,'Browse folder…',()=>task('Browse folder','Waiting for your folder selection…',()=>api.browse(folder),result=>{
     if(!result){message('Selection canceled. The previous folder is unchanged.');return}
     folder=result
     report=null
     draw()
     q('.ig-inspect').focus()
   },'Picker unavailable. Enter the full local folder path or try Browse folder again.'),'ig-browse')
   const space=make(make(box,'label','Required free space · GiB (optional)'), 'input',null,'ig-space')
   space.inputMode='decimal'
   space.value=spaceGiB
   space.placeholder='Additional space needed on this drive'
   space.oninput=()=>{
     space.removeAttribute('aria-invalid')
     spaceGiB=space.value.trim()
     report=null
     q('.ig-result')?.remove()
     message('Recheck the folder to compare free space.')
   }
   const spaceHelp=make(box,'p')
   if(!window.eccFieldHelp?.(space,'guideSpace',{host:spaceHelp}))
     spaceHelp.textContent='Use the provider’s remaining space requirement plus room for saves and backups. Blank leaves capacity unverified.'
   button(box,'Check folder',()=>inspect(()=>{draw();message('Expected files found. Review the results before continuing.')}),'ig-inspect')
   if(report){
     const result=make(box,'div',null,'ig-result')
     if(report.status==='ready')make(result,'p',report.message,'ig-check')
     if(game==='mc')row(result,'eula.txt',report.generated?'Found · decision unverified':'Missing or empty')
     row(result,'Write access',report.writable?'Confirmed':'Unconfirmed')
     row(result,'Free space',Number.isFinite(report.freeBytes)?(report.freeBytes/1073741824).toFixed(1)+' GiB':'Unknown')
     row(result,'Space target',!spaceGiB||!Number.isFinite(report.freeBytes)?'Unverified':spaceProblem(report.freeBytes,spaceGiB)?'Below '+spaceGiB+' GiB':'Meets entered '+spaceGiB+' GiB')
     if(report.edition)row(result,'Package markers',report.edition)
     if(report.prerequisite)row(result,'Prerequisites',report.prerequisite)
     if(report.candidates?.length)row(result,'Detected candidates',report.candidates.join(' · '))
     if(report.found?.length)row(result,'Found',report.found.join(' · '))
     if(report.missing?.length)row(result,'Missing or empty',report.missing.join(' · '))
     make(result,'p','Compare space and prerequisites with the publisher. Filenames alone cannot verify the build or license.')
   }
 }
 function advance(){
   if(step===8){
     const target=savedProfile
     if(!target)return picker()
     close()
     api.openServer(target)
     return
   }
   if(!api.readOnly()){
     if(step===folderStep())return inspect(()=>{step=resumeAt||step+1;resumeAt=0;draw()})
     if(step===7)return inspect(()=>{
       // A remote headless client is not another ECC server.
       if(game==='head'){step=8;draw();return}
       const selected={game,route,folder,launcher:report.launcher,spaceGiB}
       const result=api.start(selected)
       if(result?.existing){savedProfile=result.existing;step=8;draw();return}
       if(!result){
         message('Finish or discard earlier setup, then check Profiles for file warnings before starting.')
         return
       }
       close()
     })
   }
   ++step
   draw()
 }
 function draw(){
   ++epoch
   const guide=game&&catalog[game]
   const readOnly=api.readOnly()
   title.textContent=guide?(provisional(game)?'Provisional · ':'')+guide.title:'Installation guides'
   q('.ig-head small').textContent=guide?'STEP '+step+' OF 8':'SERVER SETUP'
   const track=q('.ig-track')
   track.replaceChildren()
   if(guide)for(let n=1;n<=8;n++)make(track,'span',null,n<=step?'on':'')
   scroll.replaceChildren()
   foot.replaceChildren()
   if(!guide)choosePage()
   else{
     const item=route==='connect'&&step===3?{
       where:'File Explorer · Server PC',title:'Locate your existing server folder',
       text:'Select the installation containing '+guide.launcher+'. Confirm the edition and version with the publisher. Keep the working launcher, data and account together.',
       check:'You have a backup and the server folder, separate from the player game.'
     }:guide.steps[step-1]
     const board=make(scroll,'div',null,'ig-board')
     const left=make(board,'div',null,'ig-box')
     make(left,'div',item.where,'ig-label')
     make(left,'h3',item.title)
     if(route==='connect'&&step<8)make(left,'div','Existing installation · Skip downloads and completed first-run steps. Back up saves and settings. Never replace working files.','ig-check')
     make(left,'p',item.text)
     make(left,'div',item.check,'ig-check')
     const source=make(left,'label','Official reference · Copy into your browser')
     const field=make(source,'input')
     field.readOnly=true
     field.value=guide.source
     field.onfocus=()=>field.select()
     const right=make(board,'div',null,'ig-box')
     art(right,game)
     row(right,'Source',guide.provider)
     row(right,'Look for',guide.launcher)
     if(readOnly)make(right,'p','Read-only guide. File checks and profile creation require ECC on the server PC.')
     else if(step<=folderStep()||step===7)destination(right)
     else if(step===8&&game==='head')make(right,'p','Check the remote manager and game consoles directly. ECC cannot confirm a remote raid or start a second backend from this guide.')
     else if(step===8){
       const p=savedProfile
       row(right,'Profile',p?'Saved':'Unconfirmed')
       row(right,'Server',p?.unknown||!p?'Unknown':p.online?'Running':'Stopped')
       row(right,'Ready to join',p?.online&&serverState(p).startsWith('Joinable')?'Confirmed':'Unverified')
       row(right,'Internet access',game==='spt'?'Local only':'Untested')
       make(right,'p','Status when opened. Check Server Control and Live Logs before joining.')
     }else{
       row(right,'Folder',folder)
       make(right,'p','Review the actual files and requirements. ECC will check the selected folder again before handing it to Create profile.')
     }
     if(!savedProfile)button(foot,'Back',()=>{resumeAt=0;if(step<=1||step===3&&route==='connect')picker();else{step--;draw()}},'ig-back')
     button(foot,'All games',picker,'ig-all')
     statusLine()
     if(!readOnly&&step<8)button(foot,'Save & exit',save,'ig-save')
     const label=step===8?savedProfile?'Server Control':'Return to games':!readOnly&&step===7&&game!=='head'?'Review in wizard':!readOnly&&(step===folderStep()||step===7)?'Check & continue':'Next →'
     button(foot,label,advance,'primary ig-next')
   }
   scroll.scrollTop=0
   if(dialog.open)title.focus({preventScroll:true})
 }
 function open(options={}){
   if(dialog.open)return
   route=options.route==='connect'?'connect':'install'
   game=known(options.game)?options.game:''
   step=game?options.step||1:0
   savedProfile=options.profile||null
   spaceGiB=''
   folder=''
   report=null
   resumeAt=0
   draw()
   dialog.showModal()
   fit()
   observer.observe(document.querySelector('main'))
   title.focus({preventScroll:true})
 }
 return {open,known,provisional,bookmark,spaceProblem,visible:()=>dialog.open}
}
// End of installation guide
;(function wizard(){
 const w=document.createElement('dialog')
 w.id='profileWizard'
 w.setAttribute('aria-labelledby','wizardTitle')
 document.body.append(w)
 const steps=['Game & detection','Server details','Launcher','Connections & commands','Automation & safety','Verify & create']
 const games=gameTemplates.concat({id:'custom',prefix:'SRV',name:'Custom server',capacity:16})
 // Keep the saved family IDs for compatibility. The worker binds the edition
 // independently from the verified executable and package evidence.
 const trialDefaults={
   bed:{id:'mc',prefix:'BED',profile:'Minecraft Bedrock',port:19132,capacity:10,config:'server.properties',args:''},
   terraria:{id:'terraria',prefix:'TR',profile:'Terraria',port:7777,capacity:8,config:'serverconfig.txt',args:'-config serverconfig.txt'},
   rust:{id:'rust',prefix:'RUST',profile:'Rust',port:28015,capacity:16,config:'',args:'-batchmode +server.identity home1 +server.port 28015 +server.queryport 28017'},
   ase:{id:'ark',prefix:'ASE',profile:'ARK Survival Evolved',port:7777,capacity:16,config:'ShooterGame\\Saved\\Config\\WindowsServer\\GameUserSettings.ini',args:'TheIsland?listen?Port=7777?QueryPort=27015'},
   asa:{id:'ark',prefix:'ASA',profile:'ARK Survival Ascended',port:7777,capacity:16,config:'ShooterGame\\Saved\\Config\\WindowsServer\\GameUserSettings.ini',args:'TheIsland_WP?listen -port=7777'}
 }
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
 function request(type,profile,onProgress,files,reservedId){
   if(window.eccLan)return window.eccLan.request(type,profile)
   const server=type.startsWith('server.')&&type!=='server.planning'
   if(server&&serverLost)return Promise.reject(Object.assign(Error(serverStatusError),{serverLost:true}))
   const game=type==='tools.game'||type==='tools.catalog'&&profile.imageAction==='repair'
   const bridge=window.chrome?.webview
   if(!bridge)throw Error('Desktop profile service unavailable. Restart ECC.')
   const requestId=reservedId??++nextRequest,start=performance.now()
   // Match the host's request areas. No request payload, paths or credentials
   // are copied to a link, and concurrent tasks never share a "last ID".
   function failure(error,interrupted=false){
     const [domain,verb]=type.split('.')
     const name={profiles:'Profiles',config:'Config Editor',server:'Server Control'}[domain]
     let area=''
     if(name&&verb)area=name+' · '+(verb==='checklauncher'?'CheckLauncher':verb[0].toUpperCase()+verb.slice(1))
     else if(type==='tools.game'&&/^[A-Za-z0-9]+$/.test(profile.operation)&&/^[A-Za-z0-9]*$/.test(profile.op||''))
       area=('Game tools · '+profile.operation+' '+(profile.op||'')).trimEnd()
     else if(type==='discord.request'&&profile.op==='Save')area='Discord · Save'
     else if(type==='agent.request'&&['Save','SaveWebsite'].includes(profile.op)&&
       ['hermes','local','grok','claude','codex','chatgpt'].includes(profile.provider))
       area='AI Agents '+profile.provider+' '+profile.op
     else if(type==='settings.request'&&['Save','InstallUpdate','RollbackUpdate','VerifyOffline'].includes(profile.op))
       area=(profile.op==='Save'?'Global Settings':'ECC Updates')+' · '+profile.op
     else if(type==='lifetime.request')area='Desktop lifetime'
     else if(type==='desktop.verify')area='Prerequisites'
     if(area){
       const suffix=/^[a-z0-9_-]{1,32}$/i.test(profile?.prefix||'')?' for ['+profile.prefix+']':''
       error.journal=area+suffix+' · request '+requestId
     }
     if(interrupted)error.interrupted=true
     return error
   }
   const background=type==='server.status'||type==='server.players'||(type==='server.operations'||type==='server.planning')&&profile?.op==='List'||
     type==='settings.request'&&['Health','UpdateStatus'].includes(profile?.op)
   const bridgeArea='Desktop bridge · '+type
   const report=(level,description)=>window.eccDiagnostic?.(level,bridgeArea,
     type+' · request '+requestId+' · '+description,performance.now()-start,requestId)
   // Only redirect the Journal link when this bridge can report the failure.
   function bridgeFailure(error,interrupted){
     failure(error,interrupted)
     if(typeof window.eccDiagnostic!=='function')return error
     error.reported=true
     if(error.journal)error.journal=bridgeArea+' · request '+requestId
     return error
   }
   if(!background)report('DEBUG','Submitting a request to the desktop host.')
   if(['layout.save','profiles.create','profiles.update','profiles.rename','profiles.remove','profiles.restore','profiles.launcher','profiles.credentials','config.save','config.revert','profiles.export','server.send','server.priority','server.fika','server.transport'].includes(type)||
     type==='tools.game'||type==='tools.key'&&profile.action!=='Read'||
     type==='server.planning'&&['Schedule','Cancel','Recover'].includes(profile.op)||
     type==='discord.request'&&profile.op!=='Get'||type==='agent.request'&&['Save','SaveWebsite','PickApp','UnlinkApp','ApproveStop','CheckStop','StopWhenEmpty'].includes(profile.op)||
     type==='settings.request'&&['Save','Incident','JournalExport','Private','Sanitized','Cleanup','HistoryArchive','HistoryDelete','HistoryArchiveCopy','VerifyOffline','SaveUpdatePreferences','CheckRelease','DownloadRelease'].includes(profile.op)||type==='server.operations'&&profile.op!=='List')pendingChanges.add(requestId)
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
       const localError=data.error&&!data.serverLost&&type!=='server.status'&&type!=='profiles.join'&&data.reported!==true
       if(data.error){
         if(!background)report('CONTEXT','The desktop request did not complete successfully. No automatic retry was issued.')
         if(localError)report('ERROR','The worker rejected this request. Review the related journal entry.')
       }
       else if(!background)report('CONTEXT','The desktop host returned a response to the interface.')
       if(!background||data.error||performance.now()-start>200)report('PERF','Round trip from submission to reply.')
       if(data.error){
         const error=Object.assign(Error(data.error),{servers:data.servers,serverLost:data.serverLost,reported:data.reported===true})
         reject(localError?bridgeFailure(error,false):failure(error,data.serverLost===true))
       }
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
       reject(bridgeFailure(Error(type==='agent.request'?'AI request timed out. Check the connection.':type==='settings.request'?'Settings request timed out. Review diagnostics before retrying.':type.startsWith('tools.')?'Tool timed out. Check the operation before retrying.':server?'Server request timed out. Checking current process status.':type.startsWith('config.')?'Config request timed out. Check the file on disk before retrying.':'Profile service timed out. Reload ECC to check saved profiles before retrying.'),true))
     }
     let timeout=setTimeout(expire,type==='profiles.export'||type==='profiles.browse'||type==='discord.request'&&profile.op==='ExportReplies'||type==='agent.request'&&['PickApp','LaunchApp'].includes(profile.op)||type==='settings.request'&&['Private','Sanitized','HistoryArchive','HistoryDelete','HistoryArchiveCopy','HistoryPreview','HistoryClassicPreview','VerifyOffline','InstallUpdate','RollbackUpdate'].includes(profile.op)?3600000:game?40*60*1000:server||type==='agent.request'&&['ApproveStop','CheckStop'].includes(profile.op)?15*60*1000:type==='agent.request'?130000:90000)
     bridge.addEventListener('message',receive)
     try{
       if(files)bridge.postMessageWithAdditionalObjects({type,requestId,profile},files)
       else bridge.postMessage({type,requestId,profile})
     }catch{
       done()
       report('CONTEXT','No desktop submission was confirmed. ECC did not retry the request.')
       report('ERROR','Could not submit to the desktop host. Check the current state and reopen the tool before retrying.')
       report('PERF','Time before submission failed.')
       reject(bridgeFailure(Error(type==='agent.request'?'AI request could not reach the desktop host. Reopen AI Agents.':'Desktop submission unconfirmed. Check the current state before retrying.'),true))
     }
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
     const guide=window.eccFieldHelp?.(input,'curseKey',{host:panel})
     if(guide)message.before(guide)
     test.onclick=()=>update('Test')
     async function update(action){
       if(save.disabled)return
       const value=action==='Save'?input.value.trim():undefined
       if(action==='Save'&&!value){message.textContent='Enter a key to save.';return}
       if(action==='Save'&&/[^!-~]/.test(value)){message.textContent='Use printable ASCII characters only. Remove spaces inside the key.';return}
       // The opening toggle is asynchronous. A status read must not erase
       // a new key typed or pasted before the first response arrives.
       if(action==='Save'||action==='Clear')input.value=''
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
   // Reserve the bridge number before the consent dialog. Concurrent status
   // polls can continue without changing the ID or reusing a cancelled review.
   window.eccUpdateReview=op=>{
     if(!['InstallUpdate','RollbackUpdate'].includes(op))throw Error('Unknown update review.')
     const id=++nextRequest
     let submitted=false
     return {id,async submit(payload){
       if(submitted)throw Error('This review was already submitted. Check update history.')
       submitted=true
       return (await request('settings.request',{...payload,op},undefined,undefined,id)).result
     }}
   }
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
     const sequence=acceptServers.sequence,start=performance.now()
     const reply=await request('server.operations',{...payload,op})
     if(Array.isArray(reply.servers)&&sequence===acceptServers.sequence&&performance.now()-start<6000)acceptServers(reply.servers)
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
   window.toolRequest=async(tool,p,payload={},progress,files)=>{
     const prefix=p.prefix,profileRevision=p.setup.revision
     const send=onStage=>request('tools.'+tool,{...payload,prefix,profileRevision},
       onStage?event=>{onStage(event.stage);progress?.(event)}:progress,files)
     const reply=await (tool==='game'&&window.eccOperations?.trackMod
       ?window.eccOperations.trackMod(p.prefix,payload?.operation,payload?.op,send,payload?.job):send())
     const {operation,op}=payload
     if(tool==='catalog'&&!payload.imageAction){
       const result=reply?.result,game={pz:'ProjectZomboid',mc:'Minecraft',hy:'Hytale',pw:'Palworld',vh:'Valheim',
         sf:'Satisfactory',dz:'7DaysToDie',spt:'SPT',terraria:'Terraria',rust:'Rust',ark:'Ark'}[p.id]
       if(!result||!profiles.includes(p)||prefix!==p.prefix||profileRevision!==p.setup.revision||
           result.prefix!=null&&String(result.prefix).toUpperCase()!==prefix||result.profileRevision!=null&&result.profileRevision!==profileRevision||
           game&&result.game!=null&&String(result.game).toLowerCase()!==game.toLowerCase())
         throw Error('The catalog or profile changed. Refresh the selected server.')
     }
     if(tool==='game'&&(operation==='FikaPreference'||operation==='LocalMods'&&op!=='List'||
         ({Mod:['Apply','Restore','Manage'],SptMod:['Download','Install','Enable','Disable'],
           PzMod:['Enable','Disable','Uninstall','Add','Import'],
           Hytale:['Toggle','Notes','Add','Delete','Link','CheckMods','UpdateMod']})[operation]?.includes(op)))
       window.eccProfilesLibrary?.invalidate(p)
     return reply
   }
   if(!window.eccLan)window.openDeviceLink=url=>window.chrome.webview.postMessage({type:'tools.device',url})
 }
 if(window.eccLan)window.serverRequest=async(action,p,payload={})=>{
   const lan=window.eccLan
   if(action==='send'){
     const {mode,text}=payload
     const permission=mode==='chat'?'chat':mode==='command'?'commands':null
     if(!permission||!profiles.includes(p)||!p?.online||serverLocked(p)||!p.lan?.tools?.includes(permission))throw Error('Delivery unavailable for this server.')
     const version=p.lan.revision
     if(!version||serverLocked(p)||!p.online)throw Error('Check server status before sending.')
     const result=await lan.task('game',mode,p.prefix,{text,version,confirmed:true})
     if(result?.outcome!=='adapter_returned'||!profiles.includes(p)||version!==p.lan.revision||serverLocked(p)||!p.online)
       throw Error('Delivery unconfirmed. Check the server before retrying.')
     return {result}
   }
   return request('server.'+action.toLowerCase(),{...payload,prefix:p?.prefix})
 }
 else if(nativeProfiles){
   const sending=new WeakSet()
   window.serverRequest=async(action,p,payload={})=>{
     const type='server.'+action.toLowerCase()
     const targeted=['server.send','server.players','server.transport'].includes(type)
     const pin=p?{...payload,prefix:p.prefix,profileRevision:p.setup.revision,pid:p.pid,started:action==='cancelrecovery'?p.recoveryDue:p.started}:{}
     if(!targeted)return request(type,pin)
     pin.gameIdentity=p.gameIdentity
     if(!profiles.includes(p)||!p.online||serverLocked(p)||typeof pin.gameIdentity!=='string'||!pin.gameIdentity.trim())
       throw Error('Refresh the running game before sending or querying this server.')
     const send=type==='server.send'
     if(send&&sending.has(p))throw Error('A message is already being sent to this server. Check the result before retrying.')
     if(send)sending.add(p)
     try{
       const reply=await request(type,pin)
       const row=reply?.servers?.find(s=>s.prefix===pin.prefix)
       if(!profiles.includes(p)||p.prefix!==pin.prefix||p.setup.revision!==pin.profileRevision||
          p.pid!==pin.pid||p.started!==pin.started||p.gameIdentity!==pin.gameIdentity||
          !row?.online||row.unknown||row.shutdown||row.pid!==pin.pid||row.started!==pin.started||row.gameIdentity!==pin.gameIdentity)
         throw Error('Stale response ignored. Check the current server and its output before retrying.')
       return reply
     }finally{if(send)sending.delete(p)}
   }
 }
 if(nativeProfiles)window.configRequest=async(operation,p,payload={})=>{
   const reply=await request('config.'+operation,{...payload,prefix:p.prefix,profileRevision:p.setup.revision})
   if(operation==='save'||operation==='revert')window.eccProfilesLibrary?.invalidate(p)
   return reply
 }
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
   const read=()=>request('profiles.'+tool,{id,prefix,revision,protocol,mode,password})
   const offline=tool==='verify'&&mode==='offline'&&!window.eccLan
   const token=offline?healthToken(p):null
   if(offline&&!token.pending){
     offlineReads++
     token.pending=read().finally(()=>{
       token.pending=null
       offlineReads--
       wakeHealth()
     })
   }
   const {profile,detail}=await (offline?token.pending:read())
   if(offline&&(token!==healthToken(p)||profile?.revision!==revision)){
     if(profiles.includes(p))queueHealth(p)
     throw Object.assign(Error('Settings changed. Verify again.'),{stale:true})
   }
   if(tool==='join'&&(p.setup?.revision!==revision||p.prefix!==prefix||profile?.prefix!==prefix||profile.revision!==revision))
     throw Error('Join lookup failed. Profile changed or disappeared. Reload profiles before retrying.')
   if(p.setup?.revision!==revision||p.prefix!==prefix||profile?.prefix!==prefix)throw Object.assign(Error('Reload profiles before continuing.'),{stale:true})
   if(offline&&checking!==p&&healthRunning!==token&&!healthCreating.has(p)&&Object.hasOwn(verdicts,detail?.severity)){
     if(storeHealth(p,token,detail))repaintHealth(p)
   }
   if(tool!=='verify'&&mode!=='inspect'){
     p.setup=storedSettings(profile)
     window.eccProfilesLibrary?.invalidate(p)
   }
   return detail
 }
 if(nativeProfiles)window.updateStoredProfile=async(p,changes)=>{
   const revision=p.setup?.revision,prefix=p.prefix
   if(!revision)throw Error('Reload ECC before editing this profile.')
   const {profile}=await request('profiles.update',{id:p.id,prefix,revision,changes})
   if(p.setup?.revision!==revision||p.prefix!==prefix||!profile?.revision||profile.prefix?.toUpperCase()!==prefix.toUpperCase())
     throw Object.assign(Error('Profile changed while saving. Reload ECC to confirm the saved version before retrying.'),{stale:true})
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
       addProfile.disabled=false
       showDashboard()
       if(!profiles.length)showWelcome(false)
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
     scheduleHealth()
     if(!profiles.length&&!issues.length)showWelcome(false)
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
 let preset={},fromTemplate=false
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
   const draft=d,trace=setupTrace('Leave setup')
   trace('DEBUG','Checking whether to keep the current draft.')
   const answer=await window.eccPatch.ask({
     title:'Leave setup?',tone:'warning',
     message:'Pause until ECC closes or discard this setup. Pausing clears passwords and private launch arguments. No profile will be created.',
     choices:[{value:'cancel',label:'Return to setup'},{value:'pause',label:'Pause setup'},{value:'discard',label:'Discard profile',danger:true}]
   })
   trace('PERF','Waited for the setup decision.')
   if(!w.open||draft!==d||w.hasAttribute('aria-busy'))return
   if(answer==='discard'||answer==='pause'){
     clearSecret()
     paused=answer==='pause'
     if(paused){
       // Clear editable argument text even if the user has since stepped back.
       // Keep the choice to enter credentials, never the value.
       if(d.args&&(d.overrideArgs||!nativeProfiles)){
         d.args=''
         step=Math.min(step,2)
       }
       if(credentialMode==='apply')step=Math.min(step,3)
       d.credential=''
       if(/[@/?#\\]/.test(d.address||''))d.address=''
     }else{
       unfinished=false
       d=scan=undefined
     }
     w.close()
     w.replaceChildren()
     if(paused)showWelcome()
     trace('CONTEXT',paused?'Paused setup until ECC closes. Private entries were cleared.':'Discarded the unfinished setup. No profile was created.')
   }else trace('CONTEXT','Returned to editing the profile.')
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
 const provisionalTemplate=id=>['terraria','rust','ark'].includes(id)
 function restrictManualSetup(){
   if(!provisionalTemplate(d.id))return
   Object.assign(d,{boot:false,auto:false,protocol:d.protocol==='Disabled'?'Disabled':'Console',readback:false,waiting:false,address:'',remote:''})
 }
 function choose(g,trial=null){
   activeGuide=''
   activeSpace=''
   resumed=false
   credentialMode='defer'
   clearSecret()
   let i=nativeProfiles?1:2
   const stem=trial?.prefix||defaults.get(g.id)?.prefix||g.prefix
   const candidate=()=>i===1?stem:stem.slice(0,12-String(i).length)+i
   while(profiles.some(p=>p.prefix===candidate()))i++
   const prefix=candidate()
   const name=trial?.profile||defaults.get(g.id)?.profile||(nativeProfiles&&g.id==='spt'?'Single Player Tarkov':g.name)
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
   if(!trial)restrictManualSetup()
   if(trial){
     Object.assign(d,trial,{prefix,profile:i===1?name:name+' '+i,ram:'',minRam:'',DesktopJavaPath:'',
       protocol:'Console',address:'',remote:'',launch:'Original',auto:false,boot:false,readback:false,waiting:false,
       overrideArgs:true,overrideExecutable:true})
     // Existing installations can have a different identity, world or map.
     // Require the operator to supply the working arguments rather than
     // silently using an example that could generate a different world.
     if(setupRoute==='connect'&&trial.args)d.args=''
   }
   // Capture only public template fields before overrides, detection or file import.
   fromTemplate=false
   preset={}
   for(const key of ['port','capacity','ram','remote','launch','priority','protocol','boot','readback','waiting',
     'restart','save','warning','retries','restartDelay','idleFirst','idleEmpty','monitor','poll','cpu','memory',
     'auto','drain','useIntervals']){
     const value=d[key]
     preset[key]=typeof value==='boolean'?(value?'On':'Off'):value
   }
   if(!d.ram)preset.ram='No profile maximum'
   if(scan)applyDetection()
 }
 function applyDetection(){
     // Directory uploads expose a folder name, never its local absolute path.
     d.directory=''
     d.config=scan.config
     if(!scan.launcher){
       d.executable=''
       if(nativeProfiles)d.overrideExecutable=false
     }else{
       const jar=/\.jar$/i.test(scan.launcher)
       d.executable=jar&&!nativeProfiles?'java.exe':scan.launcher
       if(nativeProfiles)d.overrideExecutable=true
       if(!nativeProfiles)d.args=jar?`-jar "${scan.launcher}" nogui`:''
     }
 }
 let issues=[],refreshing=false
 function showProfileIssues(next){
   const repaired=issues.length&&!next.length
   issues=next
   if(profiles.length||issues.length)welcome.hide()
   status.hidden=!!profiles.length&&!issues.length
   status.classList.toggle('profile-warning',!!issues.length)
   addProfile.disabled=!!issues.length
   if(!issues.length){
     status.textContent=profiles.length?'':'No profiles yet. Choose Add profile to set up your first server.'
     if(repaired&&!profiles.length)showWelcome(false)
     return
   }
   const message=issues.length+' profile file'+(issues.length===1?' needs':'s need')+' attention. '+profiles.length+' available.'
   status.textContent=message
   const review=document.createElement('button')
   review.type='button'
   review.textContent='Review files'
   review.onclick=showProfiles
   status.append(review)
   // A recheck can reveal damage during a pause. Keep the draft discard
   // reachable even while creation is blocked, so recovery can reload ECC.
   if(paused)action(status,'Discard paused setup',()=>routeWelcome('discard'))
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
   const fromButton=document.activeElement===lookup('.recheck')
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
     needsRecheck=false
     display()
     if(added)pollServers()
     const message=changed.size
       ? 'Saved files changed or disappeared for '+[...changed].join(', ')+'. Existing desktops kept. Restart ECC after reviewing unsaved work.'
       : added+(added===1?' profile':' profiles')+' added. '+issues.length+(issues.length===1?' file needs':' files need')+' attention.'
     window.eccDiagnostic?.(changed.size?'ERROR':'CONTEXT','Profiles','Rechecked files. Added '+added+', changed or missing '+changed.size+', skipped '+issues.length)
     refreshing=false
     for(const p of profiles)invalidateHealth(p)
     if(!page.hidden){mountLibrary(false,false,changed);lookup('output').textContent=message}
   }catch(err){
     if(output.isConnected)output.textContent='Recheck failed. '+err.message
     window.eccDiagnostic?.('ERROR','Profiles','Profile recheck failed. Kept the current desktops.')
   }finally{
     refreshing=false
     syncControls()
     if(fromButton&&!page.hidden&&document.activeElement===document.body)lookup('.recheck')?.focus({preventScroll:true})
   }
 }
 // Changing a profile identity invalidates desktop windows, log destinations and
 // cached route choices. Reuse the host's normal page reload only after review.
 function reloadBlocker(p){
   if(paused)return 'Return to Dashboard and resume or discard the paused setup before reloading.'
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
     settings[key]=key==='backup'?false:source[key]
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
   if(profilesPage.hidden||!canCreate())return
   const game=games.find(g=>g.id===t?.id)
   if(t?.format!=='ECC.Profile.v1'||!game||typeof t.prefix!=='string'||!/^[A-Z0-9_-]{1,32}$/.test(t.prefix)||
     !t.settings||typeof t.settings!=='object')throw Error('Select an ECC profile template exported from Profiles.')
   portableName(t.profile)
   const settings=portableSettings(t.settings)
   if(Object.keys(t.settings).length!==Object.keys(settings).length||Object.keys(t).length!==5)
     throw Error('Unexpected template fields. Export a fresh ECC profile template.')
   ++importSerial
   setupRoute=game.id==='custom'?'custom':'connect'
   scan=null
   choose(game)
   if(!duplicate&&/^[A-Z0-9]{1,12}$/.test(t.prefix)&&!profiles.some(p=>p.prefix===t.prefix))d.prefix=t.prefix
   Object.assign(d,settings,{profile:duplicate?t.profile.slice(0,23)+' copy':t.profile.slice(0,28),boot:false})
   restrictManualSetup()
   fromTemplate=true
   if(nativeProfiles)d.directory=''
   welcome.hide()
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
 let selected,detailRevision,detailPrefix,libraryScope,rows=[],checking=null,filterFrame=0,collator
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
       output.textContent='Use ECC Desktop to save templates in ECC Exports.'
       return
     }
     output.textContent='Saved portable template in ECC Exports. Paths, arguments and credentials excluded.'
     window.eccDiagnostic?.('CONTEXT','Profiles','Portable template export requested.')
   }catch(err){problem(err)}
   finally{
     button.disabled=false
     window.eccDiagnostic?.('PERF','Profiles','Template export including file selection.',performance.now()-started)
   }
 }
 function healthBusy(p){
   return checking===p||!!healthRunning&&healthRunning===healthTokens.get(p)
 }
 function paintHealth(row){
   const {p,health,requirement}=row
   if(healthBusy(p)){
     health.dataset.severity='checking'
     health.textContent='Checking…'
     requirement.title=requirement.textContent='Reviewing settings and files'
     return
   }
   const detail=currentHealth(p)?.detail
   if(!detail&&healthTokens.get(p)?.stale){
     health.dataset.severity='untested'
     health.textContent='Out of date'
     requirement.title=requirement.textContent='Verify again'
     return
   }
   const severity=detail?.severity||'untested'
   health.dataset.severity=severity
   health.textContent=verdicts[severity]||'Untested'
   requirement.textContent=detail?.findings?.find(f=>f.severity===severity)?.message||detail?.message||
     (window.eccLan?'Server paths are private to the host.':nativeProfiles?(!p.setup.directory?'Missing server folder':!p.setup.executable?'Missing launcher':'Verify settings and files'):'Preview · Files untested')
   requirement.title=requirement.textContent
 }
 function updateRows(){
   let changed=false
   if(nativeProfiles&&!window.eccLan&&window.eccProfilesLoaded){
     for(const p of profiles){
       const previous=healthTokens.get(p)
       if(previous!==healthToken(p))queueHealth(p)
     }
     wakeHealth()
   }
   if(page.hidden)return
   for(const row of rows){
     const state=row.p.nav.dataset.state
     if(row.state.textContent!==state){
       row.state.textContent=row.state.dataset.state=state
       changed=true
     }
     if(row.revision!==row.p.setup?.revision||(!window.eccLan&&row.p.setup?.waiting&&row.lastSetupState!==state)){
       row.revision=row.p.setup?.revision;row.lastSetupState=state
       if(!currentHealth(row.p))queueHealth(row.p)
       paintHealth(row)
       changed=true
       if(row.p===selected)paintSelectedHealth(selected)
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
     if(button!==next){
       // A live status sort must not blur the selected keyboard row.
       if(list.moveBefore)list.moveBefore(button,next)
       else{
         const focused=document.activeElement===button
         list.insertBefore(button,next)
         if(focused)button.focus({preventScroll:true})
       }
     }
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
   detailRevision=p?.setup?.revision
   detailPrefix=p?.prefix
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
   const guideKey=p.setup?.editionId||p.id
   if(!lan&&nativeProfiles&&guides.known(guideKey)&&!(guideKey==='mc'&&serverEditionHint(p.setup?.executable)==='bed'))
     action(tools,'First connection',()=>firstConnection(p,guideKey),'pl-guide')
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
     element(side,'div','','pl-results')
     paintSelectedHealth(p)
     for(const btn of tools.querySelectorAll('.pl-new,.pl-rename-button,.remove-profile'))btn.disabled=true
     element(side,'small','Use the server PC to create, import, export, rename, remove or recover profiles. File paths stay on that PC.','pl-note')
     return
   }
   if(nativeProfiles)action(health,'Verify',()=>verify([p])).disabled=!!checking||refreshing
   element(side,'div','','pl-results')
   paintSelectedHealth(p)
   element(side,'small','Duplicate and Export use a template without local paths, launch arguments or credentials.','pl-note')
 }
 function paintSelectedHealth(p){
   if(!p||selected!==p)return
   const host=lookup('.pl-results')
   if(!host)return
   const result=currentHealth(p)
   host.replaceChildren()
   if(window.eccLan&&!window.eccLan.granted(p.prefix,'verify'))element(host,'small','This account needs Verify permission for this profile.')
   else if(healthBusy(p))element(host,'small','Checking saved settings and files…')
   else if(window.eccLan&&result)
     element(host,'small','Last checked '+result.time+' · Offline only · '+verdicts[result.detail.severity]+' · '+result.detail.message)
   else if(result){
     element(host,'small','Last checked '+result.time+' · Offline only'+(p.setup.waiting?' · First-run setup pending. After the first clean shutdown, verify again and review the generated settings.':''))
     window.renderProfileChecks(host,p,result.detail,()=>switchDesktop(p))
   }else if(healthTokens.get(p)?.stale)element(host,'small','Out of date · Verify again')
   else if(!window.eccLan)element(host,'small',nativeProfiles?'Verify to check for missing requirements on disk. No connections will be tested.':'Desktop preview · File verification and recovery require the desktop host.')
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
   for(const button of page.querySelectorAll('.pl-new'))button.disabled=refreshing||!!issues.length||(!button.classList.contains('primary')&&(paused||needsRecheck))
   for(const button of page.querySelectorAll('.remove-profile,.pl-health button,.pl-rename button'))button.disabled=busy
   const rename=lookup('.pl-rename-button')
   if(rename)rename.disabled=busy||!!issues.length
 }
 // Identity includes a generation for file edits which leave the profile revision alone.
 // Keep only one queued job per profile and one automatic host request in flight.
 const healthTokens=new WeakMap(),healthQueue=new Set(),healthCreating=new WeakSet()
 let healthTimer,healthDue=Infinity,healthRunning=null,offlineReads=0
 function healthToken(p,replace=false){
   const revision=p.setup?.revision,prefix=p.prefix,state=p.setup?.waiting?p.nav?.dataset.state:null
   let token=healthTokens.get(p)
   if(replace||!token||token.revision!==revision||token.prefix!==prefix||token.state!==state){
     token={revision,prefix,state,stale:!!token||replace}
     healthTokens.set(p,token)
     checks.delete(p)
   }
   return token
 }
 function currentHealth(p){
   const last=checks.get(p)
   return last&&last.token===healthTokens.get(p)&&last.token.prefix===p.prefix&&last.revision===p.setup?.revision&&
     (!window.eccLan||window.eccLan.granted(p.prefix,'verify'))?last:null
 }
 function cachedHealth(p){
   const result=currentHealth(p)
   return result?{severity:result.detail.severity,checkedAt:result.checkedAt}:null
 }
 function storeHealth(p,token,detail){
   if(!profiles.includes(p)||token!==healthToken(p)||window.eccLan&&!window.eccLan.granted(p.prefix,'verify'))return false
   healthQueue.delete(p)
   checks.set(p,{token,revision:token.revision,detail,time:new Date().toLocaleTimeString(),checkedAt:Date.now()})
   return true
 }
 function wakeHealth(delay=80){
   if(!nativeProfiles||window.eccLan||!window.eccProfilesLoaded||checking||refreshing||healthRunning||offlineReads||!healthQueue.size)return
   const due=performance.now()+delay
   if(healthDue<=due)return
   clearTimeout(healthTimer)
   healthDue=due
   healthTimer=setTimeout(runHealth,delay)
 }
 function queueHealth(p){
   if(!nativeProfiles||window.eccLan||!p?.setup?.revision||healthCreating.has(p))return
   const token=healthToken(p)
   if(healthRunning!==token)healthQueue.add(p)
   wakeHealth()
 }
 function invalidateHealth(p){
   if(!p||!profiles.includes(p))return
   healthToken(p,true)
   queueHealth(p)
   repaintHealth(p)
 }
 function backgroundSummary(){
   if(checking||window.eccLan||!nativeProfiles||!profiles.length)return
   const summary=lookup('.pl-summary')
   if(!summary)return
   const done=profiles.filter(p=>currentHealth(p)).length
   const text=done===profiles.length?done+' reviewed · No connections tested.':done+' of '+profiles.length+' reviewed · Offline only'
   summary.dataset.summary=text
   summary.textContent=text
 }
 function repaintHealth(p){
   if(page.hidden)return
   const row=rows.find(r=>r.p===p)
   if(!row)return
   paintHealth(row)
   paintSelectedHealth(p)
   backgroundSummary()
   queueFilter()
 }
 function scheduleHealth(){
   if(!nativeProfiles||window.eccLan)return
   const now=Date.now()
   for(const p of profiles){
     const last=currentHealth(p)
     if(!last||now-last.checkedAt>=60000)queueHealth(p)
   }
   wakeHealth()
 }
 async function runHealth(){
   healthDue=Infinity
   if(!nativeProfiles||window.eccLan||checking||healthRunning||offlineReads)return
   if(refreshing)return
   let next=Infinity
   for(const p of healthQueue){
     if(!profiles.includes(p)||!p.setup?.revision){healthQueue.delete(p);continue}
     const token=healthToken(p)
     if(token.retryAt>performance.now()){
       next=Math.min(next,token.retryAt)
       continue
     }
     healthQueue.delete(p)
     healthRunning=token
     const start=performance.now()
     let detail,failed=false
     try{
       repaintHealth(p)
       window.eccDiagnostic?.('DEBUG','Profiles','Checking saved settings and files for '+token.prefix+'.')
       detail=await window.profileMaintenance(p,'verify','offline')
       if(!Object.hasOwn(verdicts,detail?.severity))throw Error('Missing verification result')
     }catch(err){
       failed=true
       detail={severity:'untested',message:'Offline check unavailable. Verify again.'}
       if(!err?.reported&&!err?.stale)window.eccDiagnostic?.('ERROR','Profiles','Could not finish offline checks for '+token.prefix+'.')
     }finally{
       healthRunning=null
       window.eccDiagnostic?.('PERF','Profiles','Background offline review '+token.prefix,performance.now()-start)
     }
     if(!window.eccLan&&profiles.includes(p)){
       if(token!==healthToken(p))queueHealth(p)
       else if(checking!==p){
         storeHealth(p,token,detail)
         if(failed&&!token.retryAt){
           token.retryAt=performance.now()+2000
           queueHealth(p)
         }
         window.eccDiagnostic?.('CONTEXT','Profiles',token.prefix+' offline review finished · '+detail.severity+'. No connection attempted.')
         repaintHealth(p)
       }
     }
     wakeHealth()
     return
   }
   if(Number.isFinite(next))wakeHealth(Math.max(80,next-performance.now()))
 }
 async function verify(targets){
   if(checking||refreshing||!targets.length)return
   const output=lookup('output'),summary=lookup('.pl-summary')
   if(!issues.length)output.textContent='' // Keep file errors visible during background health checks.
   const counts={}
   const began=performance.now()
   let completed=0,stale=0,problem
   const report=(state,reason,title='Verify profiles')=>{
     summary.dataset.summary=reason
     const count=completed+' of '+targets.length+' reviewed'
     if(window.eccFeedback){
       const box=window.eccFeedback(summary,{state,title,reason,started:began,
         done:completed,total:targets.length,unit:'profiles',journal:problem?.journal})
       const bar=box?.querySelector('progress')
       if(bar)bar.textContent=state==='progress'?count:''
     }else summary.textContent=state==='progress'?title+' · '+count+' · '+reason:reason
   }
   summary.replaceChildren()
   try{
     for(const p of targets){
       if(!summary.isConnected||page.hidden)return
       if(!profiles.includes(p)||window.eccLan&&!window.eccLan.granted(p.prefix,'verify'))return
       checking=p
       if(!completed)syncControls()
       const row=rows.find(row=>row.p===p)
       paintHealth(row)
       paintSelectedHealth(p)
       const token=healthToken(p),started=performance.now()
       report('progress','No connections tested','Checking '+p.profile+' ['+p.prefix+']')
       window.eccDiagnostic?.('DEBUG','Profiles','Checking saved settings and files for '+p.prefix+'.')
       let detail
       try{
         detail=window.eccLan?await window.eccLan.verifyProfile(p):await window.profileMaintenance(p,'verify','offline')
         if(!detail?.severity)throw Error('No verification results returned.')
         window.eccDiagnostic?.('CONTEXT','Profiles',p.prefix+' offline review finished · '+detail.severity+'. No connection attempted.')
       }catch(err){
         problem=err
         detail={severity:'untested',message:err.message}
         // The host records the failed request once. Keep the guidance on this
         // row, and still report failures that arose before a reply arrived.
         if(err?.reported!==true)window.eccDiagnostic?.('ERROR','Profiles','Could not finish offline checks for '+p.prefix+'.')
       }finally{window.eccDiagnostic?.('PERF','Profiles','Offline profile review '+p.prefix,performance.now()-started)}
       if(!summary.isConnected||page.hidden)return
       checking=targets[completed+1]??null
       completed++
       if(storeHealth(p,token,detail)){
         counts[detail.severity]=(counts[detail.severity]||0)+1
       }else stale++
       paintHealth(row)
       paintSelectedHealth(p)
       queueFilter()
     }
     const state=stale?'stale':counts.untested===completed&&problem?(problem.interrupted?'interrupted':'failed'):
       counts.untested?'partial':'complete'
     report(state,(completed-stale)+' reviewed · '+Object.entries(counts).map(([k,v])=>v+' '+k).join(' · ')+
       (stale?' · '+stale+' changed. Verify again':'')+'. No connections tested.')
   }finally{
     const interrupted=checking
     if(interrupted&&summary.isConnected)report('interrupted',completed+' of '+targets.length+' reviewed. Verify again to finish.')
     checking=null
     syncControls()
     wakeHealth()
     if(!summary.isConnected||profiles.some(p=>!checks.has(p)&&(!window.eccLan||p.setup?.revision&&window.eccLan.granted(p.prefix,'verify'))))scheduleHealth()
     if(interrupted&&!page.hidden){
       const row=rows.find(row=>row.p===interrupted)
       if(row)paintHealth(row)
       paintSelectedHealth(interrupted)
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
 function mountLibrary(returning=true,preparing=false,changed){
   const start=performance.now()
   const prepared=preparedLibrary
   preparedLibrary=false
   // Only reuse unchanged local rows. A LAN session must bind its controls
   // against current permissions on every visit.
   if(prepared&&returning&&!window.eccLan&&!issues.length&&rows.length===profiles.length&&
      rows.every((row,i)=>row.p===profiles[i]&&row.revision===row.p.setup?.revision)){
     window.eccDiagnostic?.('DEBUG','Profiles','Refreshing prepared library controls before first display.')
     updateRows()
     rows.forEach(paintHealth)
     paintSelectedHealth(selected)
     backgroundSummary()
     syncControls()
     scheduleHealth()
     window.eccDiagnostic?.('CONTEXT','Profiles','Opened profile library.')
     window.eccDiagnostic?.('PERF','Profiles','Opened prepared profiles library.',performance.now()-start)
     return
   }
   // Rebuild permission-bound actions. Keep only the current session's view
   // and never transfer a rename draft to another identity or disk revision.
   const session=window.eccLan?.state
   const scope=session?JSON.stringify([session.username,session.workspaceDevice,session.role]):'local'
   const previous=!prepared&&!preparing&&scope===libraryScope&&lookup('.pl-list')
   if(scope!==libraryScope)selected=undefined
   libraryScope=scope
   const sameRows=previous&&rows.length===profiles.length&&rows.every((row,i)=>row.p===profiles[i])
   const offset=previous&&previous.scrollTop
   const tools=previous?[...lookup('.pl-tools').children]:[]
   const fields=previous&&tools.map(el=>el.value)
   const active=previous&&document.activeElement
   const toolIndex=tools.indexOf(active)
   const rowFocus=active&&rows.find(r=>r.button===active)?.p
   const prior=previous&&selected&&profiles.includes(selected)&&selected.prefix===detailPrefix&&
     selected.setup?.revision===detailRevision&&!changed?.has(detailPrefix)&&selected
   const detailTop=prior&&lookup('.pl-details').scrollTop
   const rename=prior&&!window.eccLan&&!issues.length&&lookup('.pl-rename:not([hidden]) input')
   const detailAction=prior&&active?.matches('.pl-actions button,.pl-health button')&&active.textContent
   const range=active&&(active===rename||active===tools[0])&&[active.selectionStart,active.selectionEnd,active.selectionDirection]
   // A completed offline summary remains valid on return until the next check.
   // Never carry a progress message or saved result across a profile revision.
   const summary=returning&&sameRows&&!checking&&rows.every(row=>row.revision===row.p.setup?.revision&&checks.get(row.p)?.revision===row.revision)&&
     (lookup('.pl-summary').dataset.summary||lookup('.pl-summary').textContent)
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
     if(!picker.isConnected)return
     const serial=++importSerial
     const file=picker.files[0]
     if(!file)return
     picker.value=''
     const trace=setupTrace('Import template')
     const current=()=>serial===importSerial&&picker.isConnected&&!page.hidden&&canCreate()
     if(!current()){
       trace('DEBUG','Checking whether this picker can still open a draft.')
       trace('CONTEXT','Left the selected file unread because setup is unavailable.')
       trace('ERROR','Import unavailable. Use Profiles on the server PC after completing earlier setup or file checks.')
       trace('PERF','Checked import access.')
       return
     }
     try{
       trace('DEBUG','Reading a portable profile template.')
       if(file.size>16384)throw Error('Choose an ECC profile template under 16 KiB.')
       const data=await file.text()
       if(!current())return trace('CONTEXT','Ignored a late import after the selection or view changed.')
       beginTemplate(JSON.parse(data))
       trace('CONTEXT','Loaded a template for review. No profile was created.')
     }catch(err){
       if(!current())return
       const reason=err instanceof SyntaxError?'Invalid JSON. Choose an ECC profile template.':err instanceof DOMException?'Could not read the template. Check access and select the exported JSON file again.':err.message
       problem(Error(reason))
       trace('CONTEXT','Kept the existing profiles unchanged because the template could not be loaded.')
       trace('ERROR','Import stopped before saving. Check the exported template and review the correction in Profiles.')
     }finally{trace('PERF','Read and checked the selected template.')}
   }
   picker.oncancel=()=>{
     if(picker.isConnected)++importSerial
     window.eccDiagnostic?.('CONTEXT','Profiles','Canceled template selection. No profile was created.')
   }
   // Invalidate a pending read as soon as the picker reopens, even if cancelled.
   action(heading,'Import',()=>{if(canCreate()){++importSerial;picker.click()}},'pl-new').disabled=!!issues.length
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
   else backgroundSummary()
   if(offset)list.scrollTop=offset
   let focus=toolIndex>=0?lookup('.pl-tools').children[toolIndex]:rowFocus&&rows.find(r=>r.p===rowFocus&&!r.button.hidden)?.button
   if(prior&&prior===selected){
     if(detailAction)focus=[...page.querySelectorAll('.pl-actions button,.pl-health button')].find(b=>b.textContent===detailAction)
     if(rename&&!lookup('.pl-rename-button')?.disabled){
       const input=lookup('.pl-rename input')
       input.parentElement.hidden=false
       input.value=rename.value
       if(active===rename)focus=input
     }
     if(detailTop)lookup('.pl-details').scrollTop=detailTop
   }
   if(focus&&!page.hidden&&!focus.disabled){
     focus.focus({preventScroll:true})
     if(range)focus.setSelectionRange(...range)
   }
   preparedLibrary=preparing
   window.eccDiagnostic?.('CONTEXT','Profiles',preparing?'Prepared profile rows.':'Opened profile library.')
   scheduleHealth()
   window.eccDiagnostic?.('PERF','Profiles','Built the profiles library.',performance.now()-start)
 }
 window.eccProfilesLibrary={mount:mountLibrary,update:updateRows,invalidate:invalidateHealth,health:cachedHealth,
   refreshIfVisible(){if(!page.hidden)mountLibrary(false);else updateRows()}}
 if(nativeProfiles&&!window.eccLan)window.chrome?.webview?.addEventListener('message',({data})=>{
   if(data?.type!=='profiles.configChanged'||typeof data.prefix!=='string')return
   invalidateHealth(profiles.find(p=>p.prefix===data.prefix.toUpperCase()))
 })
 const steamGuides={
   vh:{steps:[
     'Check for valheim_server.exe. If you only see valheim.exe, open Valheim Dedicated Server in Steam Tools. Keep start_headless_server.bat intact. ECC stores generated launchers in its own folder.',
     'Choose a supported BAT in the server folder to inherit settings, or choose valheim_server.exe with Original mode and explicit arguments. Check -name, -world, -password and -port privately. Keep the existing world name. Check that both the game port and the next port are free.',
     'For Managed copy, apply the launcher in Server Manager before starting. Wait for “Game server connected” and verify the intended world. The default admin list is %USERPROFILE%\\AppData\\LocalLow\\IronGate\\Valheim\\adminlist.txt.'
   ],links:[['Valheim server guide','https://www.valheimgame.com/support/a-guide-to-dedicated-servers/']]},
   dz:{steps:[
     'Identify the XML named by -configfile. On build 27247313 startdedicated.bat deletes older logs and uses serverconfig.xml. Check ServerName, ServerPort, GameWorld and GameName before starting. Preserve existing saves.',
     'Choose 7DaysToDieServer.exe with Original mode or a supported BAT in the server folder. Keep startdedicated.bat intact. Confirm the launcher uses the intended XML.',
     'For Managed copy, apply the launcher in Server Manager. Check SandboxCode migration on older settings. Verify the XML, save name and base port before starting.'
   ],links:[['Server config discussion · The Fun Pimps forum','https://community.thefunpimps.com/threads/pc-a20-the-setup-server-is-missing-somefile-xml-xml-files.25852/'],
     ['Launch and shutdown example · community','https://community.thefunpimps.com/threads/botman-server-manager-official-support-thread.17793/']]},
   pw:{steps:[
     'Run PalServer.exe from the PalServer folder once. Wait for startup so Pal\\Saved\\Config\\WindowsServer is created. If you already have admin access, use /Save then /Shutdown 10 Setup in game. For a fresh console launch, use Ctrl+C in the server window and wait for exit.',
     'While stopped, back up any existing Pal\\Saved\\Config\\WindowsServer\\PalWorldSettings.ini. If missing or empty, copy DefaultPalWorldSettings.ini from the server root into WindowsServer and rename the copy PalWorldSettings.ini. Keep an existing configured file intact.',
     'Edit the active copy. Set ServerName and a private AdminPassword. In ECC choose the folder containing PalServer.exe and the active settings file. After starting, use /AdminPassword with your password in game to unlock admin commands.'
   ],links:[['Palworld installation','https://docs.palworldgame.com/getting-started/deploy-dedicated-server/'],
     ['Configuration','https://docs.palworldgame.com/settings-and-operation/configuration/'],['Admin commands','https://docs.palworldgame.com/settings-and-operation/commands/']]},
   sf:{steps:[
     'Run FactoryServer.exe once or reuse the running instance. In Satisfactory → Server Manager choose Add Server, enter the address and game port and verify the host. Claim only an unclaimed server and set an admin password. Keep existing ownership.',
     'Use the Server Manager console command quit and wait for the server to exit. Some INI files only appear after the first clean shutdown.',
     'Check FactoryGame\\Saved\\Config\\WindowsServer under the installation folder for Game.ini and Engine.ini. Back up files before editing. Use FactoryServer.exe in ECC and keep the same game port. Verify the bound reliable TCP port. On 1.2.6 confirm availability before using the ECC default -ReliablePort=8888.'
   ],links:[['Satisfactory server setup · official wiki','https://satisfactory.wiki.gg/wiki/Dedicated_servers'],
     ['Configuration files','https://satisfactory.wiki.gg/wiki/Dedicated_servers/Configuration_files']]},
   pz:{steps:[
     'Match the client and server branch. Build 27379959 sets both heap limits to 16 GB. Check RAM before running StartServer64.bat for Steam. Use StartServer64_nosteam.bat only for non-Steam. Use ProjectZomboidServer.bat only if supplied. Complete any admin prompt privately. After startup type quit, wait for saving and dismiss the pause.',
     'Open %USERPROFILE%\\Zomboid\\Server under the Windows account that ran the server. With default settings, check servertest.ini and servertest_SandboxVars.lua. Check the actual filename stem. On build 27379959 the Steam BAT forwards two arguments and the nosteam BAT forwards none.',
     'Select the folder containing the same server BAT in ECC. Use the same account, server name and INI so the intended world loads. Check your branch and give players the configured game port, normally UDP 16261.'
   ],links:[['Windows setup · The Indie Stone forum','https://theindiestone.com/forums/topic/20462-server-has-stopped-during-launch-normaltermination/'],
     ['Settings location · community','https://theindiestone.com/forums/topic/17983-server-settings-after-install-winsteam-enabled/']]}
 }
 function setupGuide(id){
   const guided=activeGuide&&globalThis.eccInstallGuides[activeGuide]
   if(guided)return {title:guided.title,links:[[guided.provider,guided.source]],steps:guided.steps.map(s=>s.title+' · '+s.text+' '+s.check)}
   if(!steamGuides[id])return globalThis.eccOtherGuides[id]||{title:'Custom server',steps:[
     'Get the dedicated server package from the game publisher. Put it in its own clean folder and back up existing saves.',
     'Follow the publisher’s first-run instructions. Wait for configuration files to appear, then use the documented shutdown command and wait for exit.',
     'Select the server folder and launcher in ECC. Match its arguments, config path and game port before starting.'
   ],links:[]}
   const [title]=steamServerFiles[id]
   return {title,links:steamGuides[id].links,steps:[
     'Choose a Steam library with space for a clean, separate server installation. Back up any existing world and settings first.',
     'Open Steam → Library. In the library filter enable Tools. Search for “'+title+'”, select that entry and click Install. Choose the library and let the download finish.',
     'For ECC setup, skip Steam’s Play button. Right-click the dedicated server → Manage → Browse local files. Keep this folder open. Read the launcher and settings instructions below before starting anything.',
     ...steamGuides[id].steps,
     'Wait for the first run to stop completely before starting from ECC. Choose this same server folder below. After creation, review the offline result. For a managed BAT, use Server Manager → Launcher → Apply managed copy or Restore original. Verify again and resolve blockers before Server Control → Start. Check Live Logs for readiness. '+(id==='vh'?'For Steam LAN use the host LAN IP and game port. For crossplay use a join code, listed server or public endpoint.':'Join using the game IP and port from a matching client.')+' Confirm that Players changes when you join and leave.'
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
   mode.onclick=()=>{unfinished=true;move(step<0?0:-1)}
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
   const trial=guides.provisional(activeGuide)?trialDefaults[activeGuide]:null
   const restricted=!!trial||provisionalTemplate(d.id)
   if(trial&&n===0)n=1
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
   if(n===0){
     const show=document.createElement('button')
     show.type='button'
     show.className='wizard-guides'
     show.textContent='Installation guides'
     show.onclick=openGuides
     q('.wTop button').before(show)
   }
   const f=q('form'), side=q('aside'),error=q('output')
   const prefs=window.eccPreferences
   const explain=(input,key=input.name)=>{
     const notes=[]
     if(key==='port'&&d.id==='vh')notes.push('Valheim also uses the next UDP port. Choose a base port from 1 to 65534.')
     if(fromTemplate&&(key in limits||flags.includes(key)||['protocol','priority'].includes(key)))notes.push('This draft started from a template. Review its values.')
     if(key==='priority'&&prefs?.DesktopProcessPriority&&prefs.DesktopProcessPriority!=='Default')
       notes.push('Global priority sets the starting choice for new profiles.')
     if(nativeProfiles&&d.id!=='custom'&&(key==='args'||key==='executable')){
       const edited=key==='args'?d.overrideArgs:d.overrideExecutable
       notes.push(edited?'Your selection replaces automatic detection.':'ECC detects this at creation unless you edit it.')
     }
     if(key==='remote'&&credentialMode==='rescan')notes.push('A supported import replaces this port.')
     if(key==='serverCredential')notes.push('Choose Configure later to skip.')
     if(key==='serverCredential'&&d.id==='pw')notes.push('Palworld shares the admin password between REST and RCON.')
     if(key==='save'){
       if(['vh','sf'].includes(d.id))notes.push('This game manages its own saves.')
       else if(!prefs?.AutoSaveEnabled)notes.push('Global automatic saving is off.')
       else if(!d.useIntervals)notes.push('Inherited interval unless the game profile supplies one: '+prefs.AutoSaveIntervalMinutes+' minutes.')
     }
     if(key==='restart'||key==='warning'){
       if(!d.auto||!prefs?.ScheduledRestartEnabled)notes.push('Interval restarts are off for this profile or in global settings.')
       else if(!d.useIntervals)notes.push(key==='restart'?'Inherited interval: '+(prefs.ScheduledRestartHours*60)+' minutes.':'Standard warnings use 60, 30, 15, 10, 5, 2 and 1 minute when applicable.')
     }
     window.eccFieldHelp?.(input,key,{preset:preset[key],note:notes.join(' ')})
   }
   function correction(input,message){
     error.textContent=message
     input.setAttribute('aria-invalid','true')
     input.focus()
     input.scrollIntoView({block:'nearest'})
   }
   f.addEventListener('input',event=>{
     event.target.removeAttribute('aria-invalid')
     error.textContent=''
   },true)
   f.addEventListener('change',event=>{
     if(event.target.name==='auto'||event.target.name==='useIntervals')
       for(const key of ['restart','warning','save'])explain(f.elements.namedItem(key))
   })
   f.addEventListener('invalid',event=>{
     // One correction at a time, including native range and pattern failures.
     event.preventDefault()
     if(event.target!==f.querySelector(':invalid'))return
     const input=event.target
     const label=input.getAttribute('aria-label')||input.name
     const guide=window.eccFieldHelp?.get(input.name)
     if(input.name==='port'&&d.id==='vh'&&!input.validity.valueMissing)
       return correction(input,label+' · Use a whole number from 1 to 65534. Valheim also needs the next UDP port.')
     correction(input,label+' · '+(input.validationMessage&&input.validity.customError?input.validationMessage:
       input.validity.valueMissing?'Enter a value before continuing.':guide?.rule||input.validationMessage))
   },true)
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
       if(nativeProfiles&&key==='executable'&&!d.overrideExecutable){d.overrideExecutable=true;explain(el)}
       if(nativeProfiles&&key==='args'&&!d.overrideArgs){d.overrideArgs=true;explain(el)}
       error.textContent=''
     }
     explain(el)
     return el
   }
   const num=(k,t,a=1,b=65535)=>field(k,t,'number',a,b)
   const check=(k,t)=>field(k,t,'checkbox')
   q('#prev').hidden=n<=0||trial&&n===1
   q('#prev').onclick=()=>render(n-1)
   steps.forEach((t,j)=>{const b=btn(`${j<n?'✓':j+1}   ${t}`,()=>render(j),side);b.disabled=j>n||trial&&j===0;b.setAttribute('aria-current',String(n===j))})
   add('h3',steps[n])
   if(restricted)note('Provisional · '+(trial?.profile||games.find(g=>g.id===d.id).name)+'. Test on a separate installation. Confirm the world, port and launch settings before starting. Automatic startup and restart are off.')
   if(n===0){
     if(scan?.problem)error.textContent=scan.problem+' Clear detection or choose the server folder to continue.'
     note('ECC runs dedicated servers. Choose the server files separately from the game you play.')
     const routes=add('div','');routes.className='wide guideSteps'
     for(const [key,label] of [['install','Install dedicated server'],['connect','Connect existing server'],['custom','Custom server setup']]){
       const route=btn(label,()=>{
         if(setupRoute===key)return
         setupRoute=key;const reset=scan&&!scan.problem;scan=null
         unfinished=true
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
     const draft=d
     let cancelled=false
     // The file input's cancel event bubbles. It must not dismiss the wizard.
     picker.oncancel=event=>{event.stopPropagation();cancelled=true}
     const detect=btn('Detect from server folder',()=>{cancelled=false;picker.click()})
     add('span',scan?`Folder · ${scan.folder}`:'Or select a template below')
     picker.onchange=()=>{
       if(cancelled||!w.open||!picker.isConnected||step!==0||draft!==d||!picker.files.length)return
       const began=performance.now()
       window.eccDiagnostic?.('DEBUG','Profiles','Checking selected server filenames for a matching launcher.')
       try{scan=detectServer(picker.files)}
       catch{scan={folder:'',problem:'Could not inspect those filenames. Check folder access and try again.'}}
       finally{window.eccDiagnostic?.('PERF','Profiles','Server folder filename check',performance.now()-began)}
       if(!scan.problem&&scan.edition==='bed')scan.problem='Bedrock needs its own server setup. It cannot use the Minecraft Java template. Keep the existing files and select the Java server folder for this guide.'
       if(scan.problem){
         // Keep the user's route, selected game and entered fields intact.
         window.eccDiagnostic?.('CONTEXT','Profiles','No suggestion applied. The previous setup is unchanged.')
         window.eccDiagnostic?.('ERROR','Profiles',scan.problem+' Clear detection and select the dedicated server folder.')
       }else{
         const game=setupRoute==='custom'?games.at(-1):games.find(g=>g.id===scan.id)||games.at(-1)
         setupRoute=game.id==='custom'?'custom':'connect'
         if(d.id===game.id)applyDetection()
         else choose(game)
         unfinished=true
         window.eccDiagnostic?.('CONTEXT','Profiles',scan.launcher?'ECC suggested a server launcher. Confirm its full path before creating the profile.':'No server launcher was selected. Review the template and choose the launch file.')
       }
       render(0)
       if(scan.problem)q('[data-guide=detectFolder]')?.focus()
     }
     const grid=add('div','');grid.className='wGames'
     for(const g of games){
       const b=btn(g.name,()=>{if(d.id!==g.id){if(g.id==='custom')setupRoute='custom';else if(setupRoute==='custom')setupRoute='install';scan=null;choose(g);unfinished=true}render(0)},grid)
       b.insertAdjacentHTML('afterbegin',icon(g.id==='custom'?'manager':g.id))
       b.setAttribute('aria-pressed',String(d.id===g.id))
     }
     note(scan?.problem?'Your setup is unchanged. Select Detect from server folder to try again, or clear detection to continue manually.':scan?'Filename suggestions only. Enter the full server folder path in Server details and confirm the launch file.':'Detection checks local filenames. No files are uploaded or changed.')
     if(scan)btn('Clear detection',()=>{
       const reset=!scan.problem
       scan=null
       if(reset)choose(games.find(g=>g.id===d.id))
       render(0)
     })
     const choices=add('div','')
     choices.className='wide wizard-choice-help'
     for(const [key,buttons] of [['setupRoute',routes.children],['id',grid.children],['detectFolder',[detect]]]){
       const [first,...peers]=buttons
       window.eccFieldHelp?.(first,key,{peers,host:choices})
     }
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
     num('port','Game port',1,d.id==='vh'?65534:65535);num('capacity','Player limit',1,9999)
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
     if(!trial)window.launchReference(d.id,f)
     else{
       file.readOnly=true
       mode.disabled=true
       if(trial.args){
         args.required=true
         args.placeholder=trial.args
         note('Use the working arguments from your test launch. Match the selected world or identity and port. Example only · '+trial.args)
       }else{
         args.readOnly=true
         note('Bedrock reads its ports and world from server.properties. Keep this argument line empty.')
       }
     }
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
       args.setAttribute('aria-label',label)
       window.eccDiagnostic?.('DEBUG','Profiles','Launcher selection in Create Profile. '+text)
     }
     file.addEventListener('input',showSource)
     mode.addEventListener('input',showSource)
     showSource()
     if(nativeProfiles)btn('Insert path…',event=>window.insertLaunchPath(event.currentTarget,args,d.directory,message=>{error.textContent=message}))
     if(nativeProfiles&&d.id!=='custom'&&!trial)note('ECC detects the launcher and arguments at creation unless you edit those fields. Verify detected values in Server Manager before starting.')
     if(!trial)num('ram','RAM limit · GiB (optional)',1,512)
     field('priority','Process priority',priorities)
     check('boot','Start with ECC').disabled=restricted
     if(!nativeProfiles)note('This preview does not copy scripts or start processes.')
     if(nativeProfiles)note('Launch arguments are saved in the profile. Do not enter passwords or tokens.')
   }
   if(n===3){
     field('protocol','Command protocol',restricted?['Console','Disabled']:protos).onchange=e=>{d.protocol=e.target.value;d.credential='';credentialMode='defer';render(n)}
     if(hasSecret(d.protocol)){
       field('address','Host address');num('remote','Command port')
       if(!nativeProfiles){
         const demo=btn(d.credential?'✓ Clear demo credential':'Set demo credential',()=>{d.credential=d.credential?'':d.protocol;render(n)})
         window.eccFieldHelp?.(demo,'demoCredential')
       }
       if(nativeProfiles){
         const mode=add('select','',add('label','Credential setup'))
         mode.name='credentialMode'
         mode.add(new Option('Configure later','defer'))
         mode.add(new Option('Set a new credential','apply'))
         mode.add(new Option('Import from server config','rescan'))
         mode.value=credentialMode
         explain(mode)
         mode.onchange=()=>{credentialMode=mode.value;render(n)}
         if(credentialMode==='apply'){
           const input=add('input','',add('label',d.protocol==='HTTPS API'?'API token':'Password or API key'))
           Object.assign(input,{name:'serverCredential',type:'password',required:true,maxLength:2048,autocomplete:'new-password'})
           explain(input)
           note('Stop the server before creating this profile. ECC saves your credential locally and updates supported game configs. Keep profiles, backups and configs private.')
         }else if(credentialMode==='rescan'){
           note('Import the credential and port from a supported server config. This replaces the command port entered above.')
         }
       }else check('readback','Read settings from config')
       check('waiting','Config pending first launch')
       note(nativeProfiles?'Missing config? Follow the first-run steps in Server details. Once the server is stopped, use Server Manager → Credentials to apply or import. ECC does not retain a pending password.':'For first launch, return to Server Manager after the game generates its config. Credentials are simulated. Never enter real passwords.')
     }else note(d.protocol==='Console'?'Commands use the server console.':'Remote commands are disabled.')
   }
   if(n===4){
     check('useIntervals','Override global intervals')
     num('restartDelay','Restart delay (sec)',0,300)
     num('idleFirst','No joins after start (min)',0,10080)
     num('idleEmpty','Empty after last departure (min)',0,10080)
     note('Zero disables idle shutdown. Global automation switches control scheduled saves and restarts.')
     check('auto','Automatic restart').disabled=restricted;check('drain','Wait for players')
     num('restart','Restart every (min)',1,2147483647);num('warning','Warning (min)',0,1440)
     num('save','Save every (min)',1,2147483647);num('retries','Retry limit',0,50)
     check('monitor','Enable monitoring')
     num('poll','Sample interval (sec)',1,300);num('cpu','CPU alert (%)',1,100);num('memory','RAM alert (%)',1,100)
   }
   if(n===5){
     if(activeGuide)note(activeSpace?'ECC will recheck your '+activeSpace+' GiB free-space target. Verify the actual build and prerequisites before launch.':'Required free space and prerequisites remain unverified. Check the provider’s current requirements before launch.')
     const auth=hasSecret(d.protocol)
     const credentialSummary=nativeProfiles?{defer:'Configure later',apply:'Apply new credential',rescan:'Import credential and port'}[credentialMode]:d.credential?'Demo credential set':'Credential pending'
     for(const [i,line] of [
       trial?.profile||games.find(g=>g.id===d.id).name,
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
     if(!w.open||!f.isConnected||window.eccLan||paused||needsRecheck||w.hasAttribute('aria-busy'))return
     const started=performance.now()
     const feedback=(state,reason,problem)=>window.eccFeedback?.(error,{state,title:n===5?'Create profile':'Check launcher',
       started,reason,journal:problem?.journal})
     const failure=err=>err?.stale?'stale':err?.interrupted?'interrupted':'failed'
     if(issues.length)return error.textContent='Review profile file issues in Profiles before continuing.'
     if(activeGuide&&(n===1||n===5)&&existingInstall(d.directory)){
       const reason='This folder already has a profile. Use Profiles to verify it or select a separate installation.'
       if(n===1)return correction(f.elements.directory,reason)
       return error.textContent=reason
     }
     if(n===0&&scan?.problem)return error.textContent=scan.problem+' Clear detection or choose the server folder to continue.'
     if(n>=2&&clientLaunchProblem(d.executable))return error.textContent=clientLaunchProblem(d.executable)
     if(n>=2&&d.id==='mc'&&activeGuide!=='bed'&&serverEditionHint(d.executable)==='bed')
       return error.textContent='Choose a Java server JAR or its startup script. Bedrock needs its own setup and cannot use Java defaults.'
     if(n>=2&&activeGuide&&(trial?serverEditionHint(d.executable)!==activeGuide:serverEditionHint(d.executable)&&serverEditionHint(d.executable)!==d.id))
       return error.textContent='The selected launcher belongs to another game or edition. Choose the launcher for this server.'
     if(n>=2&&['vh','dz'].includes(activeGuide)){
       const direct=activeGuide==='vh'?'valheim_server.exe':'7DaysToDieServer.exe'
       const wrongBatch=activeGuide==='vh'?'startdedicated.bat':'start_headless_server.bat'
       const file=d.executable.toLowerCase()
       const batch=/^(?!\.ecc-)[^\\/:*?"<>|]+\.bat$/.test(file)&&file!==wrongBatch&&
         !/^(?:startserver64(?:_nosteam)?|projectzomboidserver)\.bat$/.test(file)
       if(file===direct.toLowerCase()?d.launch!=='Original':!batch||!['Original','Managed copy'].includes(d.launch))
         return error.textContent='In the server folder, select '+direct+' with Original mode or a supported BAT with Original or Managed copy.'
     }
     for(const input of f.querySelectorAll('input[name]')){
       if(input.required&&!input.value.trim())return correction(input,(input.getAttribute('aria-label')||input.name)+' · Enter a nonblank value.')
       if(input.type==='text'&&(input.value.length>4096||/[\x00-\x1f]/.test(input.value)))
         return correction(input,'Use a single line of at most 4096 characters without control characters.')
     }
     if(n===1){
       d.prefix=d.prefix.toUpperCase()
       if(profiles.some(p=>p.prefix===d.prefix))return correction(f.elements.prefix,'That prefix is in use.')
       const name=d.profile.trim()
       if(/[[\]]|^(con|prn|aux|nul|com[0-9]|lpt[0-9])(\.|$)/i.test(name))
         return correction(f.elements.profile,'Choose a name without square brackets or a reserved Windows device name.')
       if(nativeProfiles&&profiles.some(p=>p.profile?.toUpperCase()===name.toUpperCase()))
         return correction(f.elements.profile,'Choose a different profile name. This one is already in use.')
       if(nativeProfiles&&(/[%:*?"<>|]/.test(d.directory.slice(2))||/^[a-z]:[\\/]+$/i.test(d.directory)))
         return correction(f.elements.directory,'Choose an existing server subfolder on a fixed drive without % or wildcards.')
       if(nativeProfiles&&d.config&&(/^[\\/]{2}/.test(d.config)||/[:*?"<>|]/.test(d.config.replace(/^[a-z]:[\\/]/i,''))))
         return correction(f.elements.config,'Enter a local config file path without wildcards, or leave it blank.')
     }
     if(n===3&&hasSecret(d.protocol)&&/[@/?#\\]/.test(d.address))
       return correction(f.elements.address,'Enter the host name or IP only. Remove the URL, path and credentials.')
     if(n===3&&nativeProfiles&&hasSecret(d.protocol)){
       d.readback=credentialMode==='rescan'
       if(credentialMode==='apply'){
         const input=f.elements.serverCredential
         if(input.value.trim()!==input.value)return correction(input,'Remove leading or trailing whitespace from the credential.')
         if(/[\p{Cc}\p{Zl}\p{Zp}]/u.test(input.value))return correction(input,'Remove control characters and line breaks from the credential.')
         pendingSecret=input.value
         input.value=''
       }
     }
     if(n===4&&d.auto&&d.warning>=d.restart)return correction(f.elements.warning,'Warning must be shorter than the restart interval.')
     const reviewResume=resumed&&n===5
     if(nativeProfiles&&(n===1||reviewResume||activeGuide&&n===5||(n===2&&/\.bat$/i.test(d.executable)))){
       w.setAttribute('aria-busy','true')
       const {id,directory}=d
       w.inert=true
       error.textContent='Checking the server folder and launch file…'
       feedback('pending','Waiting for the server PC to check the selected files.')
       try{
         if(activeGuide&&n===5){
           const check=await inspectSetup({id:activeGuide,route:setupRoute,directory})
           if(check?.status!=='ready'||!check.writable||['pw','mc'].includes(activeGuide)&&check.generated!==true)
             throw Error('Setup changed. Return to Server details and verify the folder and generated settings. '+(check?.message||''))
           const space=guides.spaceProblem(check.freeBytes,activeSpace)
           if(space)throw Error(space)
         }
         await request('profiles.checklauncher',{id,directory,executable:n===1&&!trial?'':d.executable})
         if(activeGuide&&n===5){
           if(window.eccLan||!window.eccProfilesLoaded||issues.length||refreshing||!w.open||paused||needsRecheck)
             throw Error('Setup access changed during verification. Check Profiles on the server PC before retrying.')
           if(existingInstall(directory))throw Error('This folder already has a profile. Verify it in Profiles before continuing.')
         }
         if(n===1)resumed=false
       }
       catch(err){error.textContent=err.message;feedback(failure(err),'Review the folder and launcher before continuing.',err);return}
       finally{w.inert=false;w.removeAttribute('aria-busy')}
     }
     if(n<5)return render(n+1)
     let created=false
     try{
       if(nativeProfiles){
         const setup=hasSecret(d.protocol)&&credentialMode!=='defer'
         if(setup&&credentialMode==='apply'&&!pendingSecret)return render(3)
         w.setAttribute('aria-busy','true')
         w.oncancel=event=>event.preventDefault()
         q('[type=submit]').disabled=true
         for(const button of w.querySelectorAll('button:enabled'))button.inert=true
         error.textContent='Saving profile…'
         feedback('pending','Waiting for the server PC to confirm creation.')
         const {credential,...profile}=d
         if(activeGuide){
           profile.guideId=activeGuide
           if(activeSpace)profile.guideSpaceBytes=Math.ceil(Number(activeSpace)*1073741824)
         }
         const saved=await request('profiles.create',profile)
         created=true
         welcome.hide()
         f.onsubmit=e=>e.preventDefault()
         unfinished=false
         const p=fromStore(saved.profile,false)
         healthCreating.add(p)
         healthQueue.delete(p)
         let problem,launcherIssue,issue
         if(setup){
           error.textContent='Profile saved. Checking credentials…'
           feedback('waiting','Waiting for credential setup to finish.')
           try{
             const task=window.profileMaintenance(p,'credentials',credentialMode,pendingSecret)
             clearSecret()
             const result=await task
             for(const key of ['remote','waiting'])p.editor.s[key]=p.setup[key]
             if(result.status!=='ready')problem=result.message
           }catch(err){issue=err;problem=err.message||'Credential setup failed. Reload profiles and rescan.'}
         }
         // Saving succeeded. A failed check must never invite a second create.
         error.textContent='Profile saved. Checking server files…'
         feedback('waiting','Waiting for offline verification.')
         const revision=p.setup.revision,token=healthToken(p)
         const began=performance.now()
         window.eccDiagnostic?.('DEBUG','Profiles','Checking the saved profile offline before first launch.')
         try{
           const detail=await window.profileMaintenance(p,'verify','offline')
           if(!detail?.severity||revision!==p.setup?.revision)throw Error('No current verification result.')
           if(!storeHealth(p,token,detail))throw Error('Settings changed. Verify again.')
           launcherIssue=detail.findings?.find(item=>item.action==='launcher'&&item.severity==='blocked')?.message
           if(activeGuide&&!launcherIssue&&detail.severity==='blocked')
             launcherIssue='Open Profiles and resolve the offline verification blockers before starting. Your profile is already saved.'
           record('Profile saved · Offline check '+detail.severity+'. '+(detail.message||'No connection tested.'),detail.severity==='ready'?'INFO':'WARN',p.name)
           window.eccDiagnostic?.('CONTEXT','Profiles','Saved profile checked offline. Game readiness still requires a start.')
         }catch(err){
           issue=err
           launcherIssue='File check incomplete. Open Profiles → Verify before starting. Your profile is already saved.'
           window.eccDiagnostic?.('ERROR','Profiles',launcherIssue)
         }finally{
           healthCreating.delete(p)
           if(!currentHealth(p))queueHealth(p)
           window.eccDiagnostic?.('PERF','Profiles','Saved profile verification',performance.now()-began)
         }
         if(problem||launcherIssue){
             record('Profile saved. Review outstanding setup in Server Manager.','WARN',p.name)
             f.replaceChildren()
             side.replaceChildren()
             q('#prev').hidden=true
             q('[type=submit]').hidden=true
             error.textContent=''
             feedback('partial','Profile saved. Review outstanding setup before starting.',issue)
             add('h3','Profile saved · '+p.prefix).dataset.credentialRecovery=''
             if(launcherIssue)note(launcherIssue)
             if(launcherIssue&&p.setup.launch==='Managed copy'&&/\.bat$/i.test(p.setup.executable))note('In Server Manager → Launcher, review the source and Apply managed copy or Restore original. Verify again before starting.')
             if(problem)note(problem)
             if(problem)note('Use Server Manager → Credentials to check setup. Do not create this profile again.')
             btn('Open Server Manager',()=>{w.close();switchDesktop(p);bringTool('Server Manager')})
             btn('Done',()=>w.close())
             return
         }
         feedback('complete','The server PC confirmed profile creation.')
         if(activeGuide){
           const guide=activeGuide
           activeGuide=''
           w.close()
           firstConnection(p,guide)
           return
         }
       }else{
         welcome.hide()
         window.registerPreviewProfile(d)
         unfinished=false
       }
       w.close()
     }catch(err){
       if(created){
         f.replaceChildren()
         side.replaceChildren()
         add('h3','Profile saved')
         btn('Done',()=>w.close())
         q('#prev').hidden=q('[type=submit]').hidden=true
         error.textContent='Profile saved. Open Profiles and recheck files before starting.'
         feedback('partial','Do not create this profile again.',err)
         return
       }
       if(err.interrupted){
         // A lost reply is not proof of failure. Never send a second create
         // until the saved profile list has been reconciled with the host.
         needsRecheck=true
         unfinished=false
         f.onsubmit=e=>e.preventDefault()
         f.replaceChildren()
         side.replaceChildren()
         q('#prev').hidden=q('[type=submit]').hidden=true
         add('h3','Save result unknown')
         btn('Open Profiles',()=>{w.close();welcome.hide();showProfiles()})
       }
       error.textContent=err.message
       if(nativeProfiles)feedback(failure(err),err.interrupted?'Open Profiles and select Recheck files before retrying to avoid a duplicate.':'Review your settings before retrying.',err)
       if(nativeProfiles)record('Profile creation failed. '+err.message,'ERROR','Program')
     }finally{
       clearSecret()
       w.oncancel=null
       q('[type=submit]').disabled=created
       w.removeAttribute('aria-busy')
       for(const button of w.querySelectorAll('button[inert]'))button.inert=false
     }
   }
 }
 // One in-memory draft owns the wizard. No paths, form contents or credentials
 // are written to browser storage. All entry points share the same guards.
 let paused=false,needsRecheck=false,resumed=false,importSerial=0,flowId=0
 const welcome=buildEccWelcome(dashboard,routeWelcome)
 // Save a position in the existing atomic local layout store. Its reserved
 // key cannot collide with a profile ID. Never store a path or wizard field.
 const guideSlot={id:'@install',prefix:'v1'}
 let activeGuide='',activeSpace=''
 const inspectSetup=async payload=>(await request('profiles.inspectsetup',payload)).detail
 const guides=buildInstallGuide({
   allowTrials:()=>nativeProfiles&&!window.eccLan,
   trace:setupTrace,
   readOnly:()=>!!window.eccLan||!nativeProfiles||paused||needsRecheck||!!issues.length||w.open&&unfinished,
   bookmark:()=>window.eccLayout.get(guideSlot),
   save:async record=>{
     const layout=record.game?{game:record.game,route:record.route,step:record.step}:{}
     await request('layout.save',{id:'@install-v1',layout})
     const current=window.eccLayout.get(guideSlot)
     for(const key of Object.keys(current))delete current[key]
     Object.assign(current,layout)
   },
   inspect:inspectSetup,
   manual(route){
     if(w.open)return step===0&&!unfinished
     if(!canCreate())return false
     startSetup(route)
     return w.open
   },
   browse:async directory=>(await request('profiles.browse',{directory,ini:false})).directory,
   openServer:p=>{if(profiles.includes(p)){switchDesktop(p);bringTool('Server Control')}},
   start({game,route,folder,launcher,spaceGiB}){
     const trial=guides.provisional(game)?trialDefaults[game]:null
     const id=trial?.id||(game==='fika'||game==='head'?'spt':game)
     const template=games.find(g=>g.id===id)
     if(!template||!guides.known(game)||window.eccLan||!nativeProfiles||!window.eccProfilesLoaded||paused||needsRecheck||issues.length||refreshing)return false
     const existing=existingInstall(folder)
     if(existing){
       if(w.open&&unfinished)return false
       if(game==='fika'&&existing.id==='spt')return {existing}
       if(w.open)w.close()
       welcome.hide()
       showProfiles()
       // A previous search can hide the very profile the guide is reopening.
       const match=rows.find(row=>row.p===existing)
       if(match?.button.hidden){
         const search=lookup('.pl-tools [type=search]')
         if(!match.label.includes(search.value.trim().toLowerCase()))search.value=''
         filterRows()
         if(match.button.hidden){lookup('#libraryFilter').value='all';filterRows()}
       }
       showDetails(existing)
       match?.button.scrollIntoView({block:'nearest'})
       lookup('output').textContent='This installation already has a profile. Verify it and open First connection. No duplicate was created.'
       return true
     }
     if(w.open&&(step!==0||unfinished))return false
     ++importSerial
     scan=null
     setupRoute=route
     choose(template,trial)
     if(trial)d.editionId=game
     activeGuide=game
     activeSpace=spaceGiB
     d.directory=folder
     // Require a deliberate choice of the executable or BAT for this world.
     if(game==='vh'||game==='dz'){
       d.executable=''
       d.overrideExecutable=true
     }else if(launcher&&game!=='head'){
       d.executable=launcher
       d.overrideExecutable=true
     }
     d.boot=false
     render(1)
     fit()
     if(!w.open)w.showModal()
     q('output').textContent='Review the checked folder and all settings. Start with ECC is off.'
     return true
   }
 })
 // Only the guided route offers to reuse an existing installation. Preserve
 // the normal wizard's support for deliberate multi-profile arrangements.
 function existingInstall(folder){
   const canonical=path=>String(path||'').trim().replace(/[\\/]+/g,'/').replace(/\/$/,'').toLowerCase()
   const key=canonical(folder)
   return key&&profiles.find(p=>canonical(p.setup?.directory)===key)
 }
 function openGuides(){
   if(!window.eccLan&&nativeProfiles&&!window.eccProfilesLoaded)return
   guides.open({route:w.open&&setupRoute==='connect'?'connect':'install'})
 }
 function firstConnection(p,key){
   if(!guides.known(key)||!profiles.includes(p))return
   // Never present a Java guide for a known legacy Bedrock profile.
   if(key==='mc'&&serverEditionHint(p.setup?.executable)==='bed')return
   guides.open({game:key,step:8,profile:p,route:'connect'})
 }
 function setupTrace(action){
   const started=performance.now(),area='First setup · request '+(++flowId)
   return (level,message)=>{
     try{window.eccDiagnostic?.(level,area,action+' · '+message,performance.now()-started)}catch{}
   }
 }
 function showWelcome(focus=true){
   if(w.open||issues.length||nativeProfiles&&!window.eccProfilesLoaded)return
   if(focus&&dashboard.hidden)showDashboard()
   welcome.show({existing:!!profiles.length,lan:!!window.eccLan,focus,
     paused:paused?games.find(g=>g.id===d.id).name+' · '+steps[step]:''})
   if(needsRecheck)welcome.warn('The last save was interrupted. In Profiles, select Recheck files before creating another profile.')
 }
 function canCreate(){
   return !window.eccLan&&!w.open&&!issues.length&&!refreshing&&!paused&&!needsRecheck&&(!nativeProfiles||window.eccProfilesLoaded===true)
 }
 function startSetup(route){
   if(!canCreate())return
   ++importSerial
   unfinished=false
   scan=null
   setupRoute=route
   choose(games[0])
   render(0)
   fit()
   w.showModal()
 }
 async function routeWelcome(route){
   if(w.open||guides.visible()||dashboard.hidden)return
   const trace=setupTrace(route)
   trace('DEBUG','Checking setup availability.')
   try{
     if(route==='guides'){
       openGuides()
       trace('CONTEXT','Opened the installation guides. No provider action was requested.')
       return
     }
     if(route==='explore'){
       welcome.hide()
       addProfile.focus()
       trace('CONTEXT','Opened the dashboard without creating a profile.')
       return
     }
     if(window.eccLan||(issues.length&&route!=='discard')||refreshing||needsRecheck||nativeProfiles&&!window.eccProfilesLoaded){
       const reason=window.eccLan?'Open ECC on the server PC to manage profile files.':needsRecheck?'The last save was interrupted. Open Profiles and select Recheck files before creating another profile.':'Wait for profile loading to finish and review any file issues in Profiles.'
       welcome.warn(reason)
       trace('CONTEXT','Kept setup closed to protect existing profiles.')
       trace('ERROR','Setup did not start. '+reason)
       return
     }
     if(paused){
       if(route==='discard'){
         const draft=d
         const answer=await window.eccPatch.ask({title:'Discard paused setup?',tone:'warning',
           message:'This clears the unfinished setup. Your server files and saved profiles stay unchanged.',
           choices:[{value:'cancel',label:'Keep setup'},{value:'discard',label:'Discard setup',danger:true}]})
         if(answer==='discard'&&paused&&draft===d&&!w.open){
           paused=unfinished=false
           d=scan=undefined
           if(issues.length)showProfileIssues(issues)
           else showWelcome()
           trace('CONTEXT','Cleared the paused setup. No profile was created.')
         }else trace('CONTEXT','Kept the paused setup.')
       }else if(route==='resume'){
         // Return to the last safe step. Recheck a resumed launch review
         // against the host even if the user skips the earlier detail steps.
         resumed=step>1
         render(step)
         fit()
         w.showModal()
         paused=false
         welcome.hide()
         q('output').textContent='Setup resumed. Re-enter any private arguments and passwords.'
         trace('CONTEXT','Resumed the existing draft for review. No profile was created.')
       }
       return
     }
     if(route==='import'){
       welcome.hide()
       showProfiles()
       const picker=lookup('.pl-heading input[type=file]')
       if(!picker||!canCreate())throw Error('Picker unavailable')
       ++importSerial
       picker.click()
       trace('CONTEXT','Opened Profiles to review an exported ECC template.')
     }else{
       if(nativeProfiles&&(route==='install'||route==='connect'))guides.open({route})
       else startSetup(route)
       trace('CONTEXT','Opened the setup guide. No profile was created.')
     }
   }catch{
     const message='Could not open this setup step. Review Profiles on the server PC and try again.'
     if(!page.hidden&&lookup('output'))lookup('output').textContent=message
     else welcome.warn(message)
     trace('CONTEXT','Stopped navigation before creating a profile.')
     trace('ERROR',message)
   }finally{trace('PERF','Setup navigation including any decision time.')}
 }
 window.openProfileWizard=(create=false)=>{
   if(w.open)return
   if(!create||window.eccLan||issues.length)return showProfiles()
   if(paused||needsRecheck)return showWelcome()
   startSetup('install')
 }
 addProfile.onclick=()=>showWelcome()
 // Let the browser measure one unopened view at a time, only while the
 // dashboard is idle. The health queue runs independently of preparation.
 // Keep chart paints, focus changes and navigation out of the hidden view.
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
