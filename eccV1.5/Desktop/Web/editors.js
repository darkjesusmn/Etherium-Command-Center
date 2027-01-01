'use strict';
;globalThis.eccScriptTrace?.('start','editors.js');
// Native profile settings and game configs persist independently. Protocol setup is available in desktop mode.
(() => {
window.eccFieldHelp?.register('editor',{
    minRam:{
      purpose:'Set the initial Java heap from the server pack’s memory guidance.',
      rule:'Optional · 1–512 whole GiB, at most the maximum heap.',blank:'Blank removes the minimum override.',
      default:'No override',example:'2',effect:'Next launch. Reapply a managed batch copy first.',
      depends:'Use a supported Minecraft launcher without conflicting JVM flags.',source:'Desktop/ProfileBridge.ps1 · UpdateProfile'
    },
    DesktopJavaPath:{
      purpose:'Choose the executable in the bin folder of a trusted local Java installation.',
      rule:'Optional · absolute path to an existing java.exe on a fixed drive.',blank:'Blank uses PATH first, then JAVA_HOME. Restart ECC after changing either.',
      default:'PATH, then JAVA_HOME',example:'C:\\Java\\bin\\java.exe',effect:'Next direct Java or JAR launch.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    RestProtocol:{
      purpose:'Match the scheme in the server’s REST configuration.',
      rule:'Choice · http or https.',blank:'An unset scheme uses http.',
      default:'http',example:'http',effect:'Used for REST requests after profile reload.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    RestPollOnlyWhenRunning:{
      purpose:'Limit REST checks to servers ECC tracks as running. Keep this on for Palworld.',
      rule:'Switch · Palworld requires On.',blank:'Off permits offline polling where supported.',
      default:'On',example:'On',effect:'Applies when monitoring reloads the profile.',source:'Desktop/ProfileBridge.ps1 · Assert-DesktopRestPolicy'
    },
    BlockStartIfRamPercentUsed:{
      purpose:'Use Task Manager’s Memory reading to choose when ECC should block another start.',
      rule:'Required number · 0–100 percent. Blocks at or above the limit.',blank:'Enter 0 to disable.',
      default:'0',example:'90',effect:'Checked before each new launch.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    BlockStartIfFreeRamBelowGB:{
      purpose:'Reserve free memory for Windows and other servers. Check available memory in Task Manager.',
      rule:'Required number · 0–2147483647 GB. Blocks below this amount.',blank:'Enter 0 to disable.',
      default:'0',example:'4',effect:'Checked before each new launch.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    StartupTimeoutSeconds:{
      purpose:'Allow enough time for readiness. Check a normal startup in Live Logs.',
      rule:'Required · 1–2147483647 whole seconds.',blank:'Enter a value. Project Zomboid uses at least 600 seconds.',
      default:'300 seconds, 600 for Project Zomboid',example:'600',effect:'Next launch.',source:'Modules/ServerManager.psm1 · _GetProfileStartupTimeoutSeconds'
    },
    BackupDir:{
      purpose:'Tell ECC where to check for backups created separately by Hytale.',
      rule:'Optional · local fixed-drive path or server subfolder without .. segments.',blank:'Blank leaves the folder unspecified and prevents ECC backup checks.',
      default:'None',example:'backup',effect:'Used for maintenance checks only. ECC does not create game backups.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    LogStrategy:{
      purpose:'Check the game’s log names. Choose one file, the newest matching file or the matching game folder.',
      rule:'Choice · SingleFile, NewestFile, PZSessionFolder, SPTSessionFolder or ValheimUserFolder.',blank:'Leave the saved strategy unchanged to keep the preset.',
      default:'Game preset',example:'NewestFile',effect:'Next launch.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    ServerLogRoot:{
      purpose:'Find the folder containing server logs in File Explorer. NewestFile uses this instead of the subfolder.',
      rule:'Optional · fixed-drive folder or path relative to the server.',blank:'Blank uses strategy-specific discovery.',
      default:'Game preset',example:'logs',effect:'Next launch.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    ServerLogSubDir:{
      purpose:'For NewestFile without a log root, copy the folder names below the server folder.',
      rule:'Optional · relative folder without wildcards or .. segments.',blank:'Blank adds no subfolder.',
      default:'Game preset',example:'Saved\\Logs',effect:'Next launch.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    ServerLogFile:{
      purpose:'Copy the filename from the log folder. Use * for a changing date or number.',
      rule:'Optional · .log or .txt pattern without folders, or $LOGFILE.',blank:'Blank removes this filename filter.',
      default:'Game preset',example:'server-*.log',effect:'Next launch.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    ServerLogPath:{
      purpose:'For a fixed log, copy the file path from File Explorer.',
      rule:'Optional · local .log or .txt path, absolute or server-relative.',blank:'Blank lets the selected strategy find the log.',
      default:'Game preset',example:'logs\\latest.log',effect:'Next launch.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    ServerLogNote:{
      purpose:'Record how you identified the right log so another operator can find it.',
      rule:'Optional · one line, up to 4096 characters without credentials.',blank:'Blank clears this note.',
      default:'Game preset',example:'New file each launch',effect:'Saved with the profile. No restart.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    CaptureOutput:{
      purpose:'Capture console lines for Live Logs when the game lacks its own usable file.',
      rule:'Switch · On or Off.',blank:'Off requests no capture.',
      default:'Game preset',example:'On',effect:'Next launch.',
      depends:'ECC can enable fallback capture or disable it to protect Valheim’s log.',source:'Desktop/ServerBridge.ps1 · LoadProfile'
    },
    DisableFileTail:{
      purpose:'Turn this on if Live Logs repeats lines from both the console and a game log.',
      rule:'Switch · On or Off.',blank:'Off allows file monitoring.',
      default:'Off unless preset',example:'Off',effect:'Next launch. ECC can use console capture instead.',source:'Desktop/ServerBridge.ps1 · LoadProfile'
    },
    SaveMethod:{
      purpose:'Choose how to save before stopping. Match the game’s documented console or API support.',
      rule:'Choice · none, rest or stdin.',blank:'An unset method falls back to none.',
      default:'Game preset',example:'stdin',effect:'Used by subsequent stops with this profile.',
      depends:'Hytale and Satisfactory manage their own saves. REST needs a configured route.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    SaveWaitSeconds:{
      purpose:'Give the game time to finish writing. Check save durations in Live Logs.',
      rule:'Required when edited · 0–600 whole seconds.',blank:'Use 0 for no wait.',
      default:'Game preset, otherwise 15 seconds',example:'30',effect:'After the next requested save during shutdown.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    GracefulStopSeconds:{
      purpose:'Allow time for a console stop to exit. Use the game’s normal shutdown duration.',
      rule:'Required · 10–480 whole seconds.',blank:'Enter a duration.',
      default:'180 seconds',example:'180',effect:'Next supported console stop. Expiry does not authorize a forced stop.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    StopMethod:{
      purpose:'Match the server’s documented shutdown method. Prefer a supported graceful stop.',
      rule:'Choose a listed method. Only ARK offers manual shutdown.',blank:'Check the game preset before leaving this unset.',
      default:'Game preset',example:'stdin',effect:'Next stop using this profile.',
      depends:'Hytale uses stdin. Killing a process can lose unsaved progress.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    StdinSaveCommand:{
      purpose:'Copy the game’s save command from its console documentation for stdin saves.',
      rule:'Optional · one line, up to 4096 characters without credentials.',blank:'Blank tries the legacy save command if available.',
      default:'Game preset',example:'save-all',effect:'Next console save.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    StdinStopCommand:{
      purpose:'Find the graceful exit command in the game’s server console help.',
      rule:'One line up to 4096 characters. Supply a command for stdin.',blank:'Blank can prevent graceful shutdown.',
      default:'Game preset',example:'stop',effect:'Next console stop.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    StdinPreferWindow:{
      purpose:'Use the game’s console window when the batch launcher receives typed commands instead.',
      rule:'Switch · On or Off.',blank:'Off prefers the owned input stream where supported.',
      default:'Game preset',example:'Off',effect:'Next supported console command.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    StdinWindowProcessName:{
      purpose:'Find the process hosting the console in Task Manager and enter its name without the extension.',
      rule:'Optional · process name without a path or wildcards.',blank:'Blank uses the profile process name.',
      default:'Profile process',example:'java',effect:'Next window-based command.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    Commands:{
      purpose:'Edit the saved command map using the game preset as a model.',
      rule:'Optional JSON object · up to 16384 characters and 9 levels. Each command must be an object.',blank:'Use {} to clear the map.',
      default:'Game preset',example:'{"players":{"Type":"Rcon","Command":"list"}}',effect:'Used after the profile reloads.',
      depends:'No credentials, forbidden commands or {player} placeholders.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    ExtraCommands:{
      purpose:'Keep extra command definitions from the game template separate from the main map.',
      rule:'Optional JSON object · up to 16384 characters and 9 levels. Each definition must be an object.',blank:'Use {} to clear extras.',
      default:'Game preset',example:'{"users":{"Type":"Rcon","Command":"list"}}',effect:'Saved with the profile. Check the active command map separately.',
      depends:'No credentials, forbidden commands or {player} placeholders.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    Misc:{
      purpose:'Keep game-specific options from the existing profile. Add only documented settings.',
      rule:'Optional JSON object · up to 16384 characters and 9 levels, without credentials.',blank:'Use {} to clear these options.',
      default:'Game preset or {}',example:'{"Region":"West"}',effect:'Depends on the feature reading the profile.',source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    },
    Other:{
      purpose:'Preserve custom fields from imported profiles. Saving replaces the whole extension set.',
      rule:'Optional JSON object · up to 16384 characters and 9 levels. Keys start with Custom or X_, or are Metadata, Extensions or Tags.',
      blank:'Use {} to remove these fields.',default:'{}',example:'{"Tags":["Test"]}',effect:'Stored with the profile. No restart for metadata.',
      source:'Desktop/ProfileBridge.ps1 · Set-AdvancedField'
    }
});
  const failureState=error=>error?.stale?'stale':error?.interrupted||error?.name==='AbortError'||error?.name==='TimeoutError'?'interrupted':'failed'
  function editorFeedback(body,title,workspace){
    const started=performance.now()
    return (state,reason,error)=>{
      const target=(workspace?.body||body).querySelector('.edfoot,.edstatus')
      if(target)window.eccFeedback?.(target,state?{state,title,reason,started,journal:error?.journal}:null)
    }
  }
  // Only fixed UI operation names and profile identifiers belong in diagnostics.
  // Keep file contents, arguments, credential values and exceptions in the editor.
  function editorTrace(name,p,action){
    const started=performance.now()
    const report=(level,text,ms)=>window.eccDiagnostic?.(level,name,'['+p.prefix+'] '+action+' · '+text,ms)
    report('DEBUG','Started the editor action.')
    return {
      fail:()=>report('ERROR','Could not complete the action. Review the editor status before retrying.'),
      context:text=>report('CONTEXT',text),
      finish:()=>report('PERF','Editor action including UI updates',performance.now()-started)
    }
  }
  const templates = {
    custom:['','',27015,'Console',0,'server.ini','MaxPlayers','Port','[Server]','admins.txt','// One player ID per line'],
    mc:['java.exe','-jar server.jar nogui',25565,'RCON',25575,'server.properties','max-players','server-port','motd=Survival\ndifficulty=normal\ngamemode=survival\npvp=true\nview-distance=10\nenable-rcon=true','whitelist.json','[]'],
    pz:['StartServer64.bat','-servername servertest',16261,'RCON',27015,'servertest.ini','MaxPlayers','DefaultPort','PublicName=Riverside\nOpen=true\nPVP=false\nPauseEmpty=true\nSaveWorldEveryMinutes=10\nMods=\nWorkshopItems=','servertest_SandboxVars.lua','SandboxVars = {\n    VERSION = 5,\n    Zombies = 4,\n    WaterShut = 3,\n}'],
    vh:['start_headless_server.bat','-nographics -batchmode -world Meadows -port 2456',2456,'Console',0,'adminlist.txt','','','// One platform user ID per line','permittedlist.txt','// Empty allows unrestricted access'],
    hy:['start.bat','-jar HytaleServer.jar --assets Assets.zip',5520,'Console',0,'config.json','MaxPlayers','','{"ServerName":"Orbis","MaxViewRadius":12,"Defaults":{"World":"default"}}','permissions.json','{"users":{},"groups":{}}'],
    pw:['PalServer.exe','-useperfthreads -NoAsyncLoadingThread -UseMultithreadForDS',8211,'RCON',25575,'PalWorldSettings.ini','ServerPlayerMaxNum','PublicPort','[/Script/Pal.PalGameWorldSettings]\nOptionSettings=(ServerName="Palpagos",Difficulty=None,RCONEnabled=True,RCONPort=25575)','Engine.ini','[OnlineSubsystemUtils.IpNetDriver]\nNetServerMaxTickRate=60'],
    sf:['FactoryServer.exe','-unattended -Port=7777',7777,'HTTPS API',7777,'Game.ini','','','[/Script/Engine.GameSession]\nMaxPlayers=4','Engine.ini','[/Script/OnlineSubsystemUtils.IpNetDriver]\nNetServerMaxTickRate=30'],
    dz:['startdedicated.bat','-configfile=serverconfig.xml -dedicated',26900,'Telnet',8081,'serverconfig.xml','ServerMaxPlayerCount','ServerPort','<ServerSettings>\n  <property name="ServerName" value="Navezgane"/>\n  <property name="TelnetEnabled" value="true"/>\n</ServerSettings>','serveradmin.xml','<adminTools>\n  <users/>\n</adminTools>'],
    spt:['SPT.Server.exe','',6969,'HTTPS API',6969,'http.json','','port','{"ip":"127.0.0.1","backendIp":"127.0.0.1"}','fika.json','{"headless":{"enabled":false},"coop":{"friendlyFire":true}}']
  }
  const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'})[c])
  const action=(id,label,primary=false)=>'<button data-action="'+id+'" class="'+(primary?'primary':'')+'">'+esc(label)+'</button>'
  const tabs=['Overview','Launcher','Connections','Credentials','Files','Monitoring','Automation','Safety','Verify']
  const protos=['Console','RCON','Telnet','REST','HTTPS API','Disabled']
  const hasSecret=route=>['RCON','Telnet','REST','HTTPS API'].includes(route)
  const priorities=['Default','Idle','Below normal','Normal','Above normal','High','Realtime']
  window.profileOptions={protos,hasSecret,priorities}
  const verdicts={ready:'Ready',pending:'Pending first launch',optional:'Optional setup',mismatch:'Settings differ',blocked:'Cannot start',untested:'Untested'}
  const repairs={
    shutdown:['Review shutdown','Save & shutdown'],commands:['Review commands','Commands'],
    general:['Edit profile','General'],monitor:['Review monitoring','Monitoring'],
    safety:['Review safety','Safety'],automation:['Review timers','Automation'],
    launcher:['Review launcher','Launcher','executable'],java:['Locate Java','Launcher','DesktopJavaPath','java'],
    config:['Locate config','Files','config'],files:['Review files','Files'],
    logs:['Locate logs','Logs','ServerLogPath'],credentials:['Configure credentials','Credentials'],
    connections:['Review connection','Connections'],import:['Review credential import','Credentials']
  }
  window.renderProfileChecks=(host,p,result,leave=()=>{})=>{
    const revision=p.setup?.revision
    const add=(parent,tag,text)=>{const el=document.createElement(tag);el.textContent=text;parent.append(el);return el}
    const go=(row,label,fn)=>{
      const b=add(row,'button',label)
      b.type='button'
      b.onclick=()=>{
        const trace=editorTrace('Profile verification',p,'repair')
        try{
          if(p.setup?.revision!==revision||!profiles.includes(p)){b.disabled=true;add(row,'small','Profile changed. Run verification again.');return}
          trace.context('Opening the selected review step. No files have been changed.')
          leave()
          fn()
        }catch(err){trace.fail();throw err}finally{trace.finish()}
      }
    }
    const list=result.findings?.length?result.findings:[{severity:result.severity||'untested',message:result.message}]
    for(const item of list){
      const row=add(host,'div','')
      row.className='ecc-finding'
      row.dataset.severity=item.severity
      add(row,'strong',verdicts[item.severity]||'Review')
      add(row,'span',item.message)
      const plan=repairs[item.action]
      if(!plan)continue
      let [label,page,key,resource]=plan
      if(item.action==='logs'&&item.message.includes('ServerLogRoot'))key='ServerLogRoot'
      const suggestion=key&&result.discovery?.[resource||key]
      if(suggestion)add(row,'small','Detected · '+suggestion)
      go(row,label,()=>{
        const tool=tabs.includes(page)?'Server Manager':'Profile Editor'
        bringTool(tool)
        const editor=editorsFor(p).find(el=>el.closest('.window')?.dataset.name===tool)
        editor?.querySelector('[data-action="page:'+page+'"]')?.click()
        const field=key?editor?.querySelector('[data-key="'+key+'"]'):editor?.querySelector(item.action==='import'?'[data-action="credentials:rescan"]':item.action==='credentials'?'[data-secret]':'[data-key]')
        if(!field)return
        field.scrollIntoView({block:'center'})
        field.focus()
        if(suggestion&&!field.disabled&&field.value!==suggestion){
          const use=document.createElement('button')
          use.type='button';use.className='edwide'
          use.textContent='Use detected path · '+suggestion
          use.onclick=()=>{
            if(revision!==p.setup?.revision)return
            field.value=suggestion
            field.dispatchEvent(new Event('input',{bubbles:true}))
            use.remove()
            field.focus()
          }
          field.closest('label').before(use)
        }
      })
    }
  }
  window.openProfileVerification=p=>{
    bringTool('Profile Editor')
    const editor=editorsFor(p).find(el=>el.closest('.window')?.dataset.name==='Profile Editor')
    editor?.querySelector('[data-action="page:Verify"]')?.click()
  }
  function editorsFor(p){
    // Inactive desktops keep their windows off-DOM during asynchronous writes.
    const editors=new Set(document.querySelectorAll('.eccEditor'))
    for(const w of p.windows)for(const editor of w.querySelectorAll('.eccEditor'))editors.add(editor)
    return [...editors].filter(el=>el.editorProfile===p)
  }
  function notifyEditors(body,p){
    for(const sibling of editorsFor(p)){
      if(sibling!==body)sibling.dispatchEvent(new CustomEvent('settingsSaved',{detail:p}))
    }
  }
  function defaults(p){
    const [executable,args,port,protocol,remote]=templates[p.id]??templates.custom
    return {profile:p.profile,capacity:p.capacity,executable,args,config:'',port,protocol,remote:remote||'',address:'127.0.0.1',directory:nativeProfiles?'':'Servers\\'+p.prefix,
      priority:'Normal',launch:'Managed copy',DesktopJavaPath:'',minRam:'',ram:['mc','hy'].includes(p.id)?8:'',auto:!!p.auto,boot:false,save:5,restart:360,warning:5,
      poll:5,cpu:90,memory:90,monitor:true,backup:false,drain:true,idleFirst:0,idleEmpty:0,restartDelay:10,useIntervals:false,retries:3,credential:'',readback:true,waiting:false}
  }
  window.previewProfileDefaults=(id,prefix,profile,capacity)=>defaults({id,prefix,profile,capacity,auto:true})
  // Extended settings are projected from the saved profile by ProfileBridge.
  // Keep them out of creation defaults and send only fields explicitly edited.
  const advanced={
    'REST & startup':[
      ['RestProtocol','REST protocol',['http','https']],['RestPollOnlyWhenRunning','Poll REST only while running (required for verified ownership)','check'],
      ['BlockStartIfRamPercentUsed','Block start at RAM used (%)','number'],
      ['BlockStartIfFreeRamBelowGB','Block start below free RAM (GB)','number'],
      ['StartupTimeoutSeconds','Startup timeout (sec)','number'],['BackupDir','Backup directory']
    ],
    Logs:[
      ['LogStrategy','Discovery',['SingleFile','NewestFile','PZSessionFolder','SPTSessionFolder','ValheimUserFolder']],
      ['ServerLogRoot','Log root'],['ServerLogSubDir','Subfolder'],['ServerLogFile','Filename'],
      ['ServerLogPath','Explicit path'],['ServerLogNote','Discovery note'],
      ['CaptureOutput','Capture output','check'],['DisableFileTail','Disable file tail','check']
    ],
    'Save & shutdown':[
      ['SaveMethod','Save method',['none','rest','stdin']],
      ['SaveWaitSeconds','Wait after save (sec)','number'],
      ['GracefulStopSeconds','Wait for stdin exit (10–480 sec, no forced stop)','number'],
      ['StopMethod','Stop method',['processKill','processName','SatisfactoryApi','stdin']],
      ['StdinSaveCommand','Console save command'],['StdinStopCommand','Console stop command'],
      ['StdinPreferWindow','Prefer console window','check'],['StdinWindowProcessName','Window process name']
    ],
    Commands:[['Commands','Profile commands','json'],['ExtraCommands','Extra commands','json']],
    'Misc & other':[['Misc','Miscellaneous settings','json'],['Other','Additional fields','json']]
  }
  const structured=Object.values(advanced).flat().filter(([, ,type])=>type==='json')
  const advancedText=Object.values(advanced).flat().filter(([, ,type])=>!type)
  function initial(p){
    const [,,,,,file,maxKey,portKey,base,extra,extraBody]=templates[p.id]??templates.custom
    const s=defaults(p)
    if(p.setup){
      if(nativeProfiles)for(const [key,,type] of Object.values(advanced).flat())
        s[key]=type==='json'?'{}':type==='check'?false:''
      for(const key of Object.keys(s)){
        if(Object.hasOwn(p.setup,key))s[key]=typeof s[key]==='number'&&p.setup[key]!==''?Number(p.setup[key]):p.setup[key]
      }
    }else if(hasSecret(s.protocol))s.credential=s.protocol
    const {executable,args,port}=s
    const cap=p.id==='sf'?'MaxPlayers':maxKey
    let text=base
    if(p.setup){
      const rcon=s.protocol==='RCON',telnet=s.protocol==='Telnet'
      if(p.id==='mc')text=text.replace('enable-rcon=true','enable-rcon='+rcon)+(rcon?'\nrcon.port='+s.remote:'')
      if(p.id==='pz'&&rcon)text+='\nRCONPort='+s.remote
      if(p.id==='pw')text=text.replace('RCONEnabled=True,RCONPort=25575',rcon?'RCONEnabled=True,RCONPort='+s.remote:'RCONEnabled=False')
      if(p.id==='dz')text=text.replace('name="TelnetEnabled" value="true"','name="TelnetEnabled" value="'+telnet+'"')
        .replace('</ServerSettings>',(telnet?'  <property name="TelnetPort" value="'+s.remote+'"/>\n':'')+'</ServerSettings>')
    }
    for(const [k,v] of [[cap,p.capacity],[portKey,port]]){
      if(!k)continue
      if(p.id==='pw')text=text.slice(0,-1)+','+k+'='+v+')'
      else if(p.id==='dz')text=text.replace('</ServerSettings>','  <property name="'+k+'" value="'+v+'"/>\n</ServerSettings>')
      else if(file.endsWith('json'))text=JSON.stringify({...JSON.parse(text),[k]:v},null,2)
      else if(p.id==='sf') text=text.replace(/MaxPlayers=\d+/,'MaxPlayers='+v)
      else text+='\n'+k+'='+v
    }
    const docs=[{file,text,displayPath:p.setup?.config||file},{file:extra,text:extraBody}]
    for(const doc of docs)doc.draft=doc.text
    return {docs,cap,portKey,s,baseline:{args,executable},drafts:{}}
  }
  window.initializePreviewEditor=p=>p.editor??=initial(p)
  function applySavedSettings(state,p,edits){
    for(const key of Object.keys(edits))state.s[key]=p.setup[key]
    // ECC regenerates its Palworld arguments when port or capacity changes.
    // Keep both the next Launcher edit and Original on the saved argument line.
    if(p.id==='pw'&&!Object.hasOwn(edits,'args')&&('port' in edits||'capacity' in edits)){
      const args=p.setup.argsHidden?'':p.setup.args
      if(state.baseline.args===state.s.args)state.baseline.args=args
      state.s.args=args
    }
  }
  // Generated fields replace the original value spans. Preserve comments, ordering and custom keys.
  function parse(doc){
    const text=doc.draft,fields=[]
    const add=(key,value,at,encode=String,section='',kind='')=>fields.push({key,value,at,end:at+value.length,encode,section,kind})
    if(/\.json$/i.test(doc.file)){
      const obj=JSON.parse(text)
      if(!obj||typeof obj!=='object')throw Error('Expected a JSON object or array.')
      // Walk validated tokens by source position. Never stringify the document
      // (would reorder integer keys, round large IDs and discard whitespace).
      const stack=[]
      for(const m of text.matchAll(/"(?:[^"\\]|\\.)*"|true|false|null|-?\d+(?:\.\d+)?(?:[Ee][+-]?\d+)?|[{}\[\]]/g)){
        const token=m[0],parent=stack.at(-1)
        if(token==='}'||token===']'){stack.pop();continue}
        if(parent&&!parent.array&&parent.key===undefined){parent.key=JSON.parse(token);continue}
        const key=!parent?'':parent.array?'['+(parent.index++)+']':parent.key
        if(parent)delete parent.key
        if(token==='['||token==='{'){
          if(stack.length>128)throw Error('Deep nesting requires Raw mode.')
          stack.push({array:token==='[',index:0,path:[parent?.path,key].filter(Boolean).join(' › ')})
          continue
        }
        const kind=token[0]==='"'?'string':token==='null'?'null':/true|false/.test(token)?'bool':'number'
        add(key,token,m.index,kind==='string'?JSON.stringify:String,parent.path,kind)
        if(kind==='string')fields.at(-1).value=JSON.parse(token)
      }
    }else if(/\.xml$/i.test(doc.file)){
      if(/<!DOCTYPE/i.test(text))throw Error('XML with a DTD requires an external editor.')
      const xml=new DOMParser().parseFromString(text,'application/xml')
      if(xml.querySelector('parsererror'))throw Error('Check XML tags and quoted attributes.')
      const elements=xml.getElementsByTagName('*')
      let index=0
      for(const m of text.matchAll(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<[^!/?\s>]+(?:[^"'<>]|"[^"]*"|'[^']*')*>/g)){
        if(/^<[!?]/.test(m[0]))continue
        const el=elements[index++]
        if(!el||!el.hasAttribute('name')||!el.hasAttribute('value'))continue
        for(const a of m[0].matchAll(/\s+([^\s=]+)\s*=\s*("([^"]*)"|'([^']*)')/g)){
          if(a[1]!=='value')continue
          const raw=a[3]??a[4]
          add(el.getAttribute('name'),raw,m.index+a.index+a[0].length-raw.length-1,esc)
          fields.at(-1).value=el.getAttribute('value')
        }
      }
    }else if(/\.txt$/i.test(doc.file)){
      for(const m of text.matchAll(/^([ \t]*)(?![;#]|\/\/)([^\s;#]+)(?=[ \t]*(?:\/\/|[;#]|$))/gm))add('Player ID',m[2],m.index+m[1].length,String,'Access list')
    }else if(/^PalWorldSettings\.ini$/i.test(doc.file)){
      const tuple=/^[ \t]*OptionSettings[ \t]*=[ \t]*\(([^\r\n]*)\)[ \t]*(?:[;#].*)?$/im.exec(text)
      if(!tuple)throw Error('Expected OptionSettings=(…).')
      const offset=tuple.index+tuple[0].indexOf('(')+1
      const option=/[ \t]*(\w+)[ \t]*=[ \t]*("(?:\\.|[^"\\])*"|[^,()"\s]*)[ \t]*(?:,|$)/gy
      while(option.lastIndex<tuple[1].length){
        const m=option.exec(tuple[1])
        if(!m)throw Error('Nested Palworld options require Raw mode.')
        const quoted=m[2].startsWith('"')
        add(m[1],m[2],offset+m.index+m[0].match(/^[^=]+=[ \t]*/)[0].length,quoted?JSON.stringify:String,'',quoted?'string':'option')
        if(quoted)fields.at(-1).value=JSON.parse(m[2])
      }
    }else if(/\.ya?ml$/i.test(doc.file)){
      // Only plain mapping scalars. Skip list items, aliases, block text,
      // multiline strings and flow collections instead of guessing their spans.
      const parents=[]
      if(/^[^#\r\n]*:\s*[|>{[&*!'"]/m.test(text))throw Error('Complex YAML requires Raw mode.')
      for(const m of text.matchAll(/^( *)([\w.-]+) *: *(.*)$/gm)){
        while(parents.length&&parents.at(-1).indent>=m[1].length)parents.pop()
        const raw=m[3].replace(/(?:^| +)#.*$/,'').trimEnd()
        if(!raw){parents.push({key:m[2],indent:m[1].length});continue}
        if(!/^(?:true|false|-?\d+(?:\.\d+)?)$/i.test(raw))continue
        add(m[2],raw,m.index+m[0].length-m[3].length,String,parents.map(x=>x.key).join(' › '),/true|false/i.test(raw)?'bool':'number')
      }
    }else{
      let offset=0
      for(const line of text.split('\n')){
        const m=line.match(/^(\s*([\w.-]+)\s*=\s*)(.*)$/)
        if(m&&m[3]!=='{'){
          const value=doc.file.endsWith('.lua')?m[3].replace(/,\s*$/,''):m[3]
          add(m[2],value,offset+m[1].length)
        }else if(!m&&!/^\s*($|[;#[}]|--)/.test(line))throw Error('Expected key=value near '+line.slice(0,30))
        offset+=line.length+1
      }
    }
    return fields
  }
  function verifyDoc(state,p,doc){
    const fields=parse(doc)
    const patch={}
    if(doc===state.docs[0]){
      for(const [key,name,min,max] of [[state.cap,'capacity',Math.max(1,p.players),9999],[state.portKey,'port',1,65535]]){
        if(!key)continue
        const matches=fields.filter(f=>f.key===key)
        if(matches.length!==1||!/^\d+$/.test(matches[0].value)||+matches[0].value<min||+matches[0].value>max)throw Error(key+' must appear once, between '+min+' and '+max+'.')
        patch[name]=Number(matches[0].value)
      }
    }
    return patch
  }
  function highlight(text,ink){
    const content=document.createDocumentFragment()
    const tokens=/(^[ \t]*(?:#|;|\/\/|--).*?$)|("(?:[^"\\\r\n]|\\.)*")|(\b(?:true|false|True|False|null|\d+)\b)|((?<![\w.-])[\w.-]+(?=[ \t]*=))|([<>{}\[\]])/gm
    let pos=0
    for(const m of text.matchAll(tokens)){
      const token=document.createElement('span')
      token.className='tok'+m.findIndex((v,i)=>i&&v!==undefined)
      token.textContent=m[0]
      content.append(text.slice(pos,m.index),token)
      pos=m.index+m[0].length
    }
    content.append(text.slice(pos)+'\n')
    ink.replaceChildren(content)
  }
  function configEditor(body,p,state,log,refresh){
    let index=0,mode='Raw'
    body.classList.add('cfg')
    function paint(){
      const doc=state.docs[index]
      body.innerHTML='<div class="edbar"><select aria-label="Config file">'+state.docs.map((d,i)=>'<option value="'+i+'" '+(i===index?'selected':'')+'>'+esc(d.displayPath||d.file)+(d.text===d.draft?'':' •')+'</option>').join('')+'</select>'+action('raw','Raw',mode==='Raw')+action('fields','Generated',mode!=='Raw')+action('reset','Revert')+action('save','Save',true)+'</div><div class="edstage"></div><div class="edstatus"><output></output><span>UTF-8 · LF</span></div>'
      const stage=body.querySelector('.edstage'),msg=body.querySelector('output'),picker=body.querySelector('select')
      const report=s=>{msg.textContent=s;msg.dataset.tip=s}
      const update=()=>{picker.selectedOptions[0].textContent=(doc.displayPath||doc.file)+(doc.draft!==doc.text?' •':'');report(doc.draft===doc.text?'Session file':'Unsaved draft')}
      picker.onchange=()=>{index=Number(picker.value);mode='Raw';paint()}
      function save(){
        try{
          const patch=verifyDoc(state,p,doc)
          if(!nativeProfiles){
            Object.assign(state.s,patch)
            if(patch.capacity)p.capacity=patch.capacity
          }
          doc.previous=doc.text
          doc.text=doc.draft
          update();refresh();notifyEditors(body,p);log('Config saved in preview · '+doc.file);report('Saved in session · applies on restart')
        }catch(err){report(err.message)}
      }
      body.onkeydown=e=>{if(e.ctrlKey&&e.key.toLowerCase()==='s'){e.preventDefault();save()}}
      const on=(a,fn)=>body.querySelector('[data-action="'+a+'"]').onclick=fn
      on('save',save)
      on('reset',e=>{
        if(e.currentTarget.textContent!=='Confirm'){e.currentTarget.textContent='Confirm';report('Revert to '+(doc.draft!==doc.text?'last save':'previous version')+'?');return}
        doc.draft=doc.draft!==doc.text?doc.text:doc.previous??doc.text;paint()
      })
      on('raw',()=>{mode='Raw';paint()})
      on('fields',()=>{try{doc.previewFields=parse(doc);mode='Generated';paint()}catch(err){report(err.message)}})
      update()
      renderDocument(stage,doc,mode,update,report,p)
    }
    body.addEventListener('settingsSaved',e=>{
      if(e.detail===p && index===0 && state.docs[0].draft===state.docs[0].text)paint()
    })
    paint()
  }
  const fieldViews=new WeakMap()
  const gameLabels={mc:'Minecraft',hy:'Hytale',pz:'Project Zomboid',vh:'Valheim',pw:'Palworld',sf:'Satisfactory',dz:'7 Days to Die',spt:'SPT'}
  function settingInfo(f){
    const title=f.key.replace(/([a-z0-9])([A-Z])/g,'$1 $2').replace(/[_.-]+/g,' ').replace(/^./,c=>c.toUpperCase())
    const key=title.toLowerCase()
    const section=f.section&&f.section!=='General'?f.section:
      /port|address|rcon|telnet|http|network|bind|server ip/.test(key)?'Network':
      /password|permission|admin|whitelist|access|ban |auth|secret|token/.test(key)?'Access':
      /spawn|loot|pvp|difficulty|damage|death|zombie|experience|craft|raid|combat/.test(key)?'Gameplay':
      /world|seed|distance|radius|weather|time|terrain|map /.test(key)?'World':
      /player|server|motd|public|description|name/.test(key)?'Server':'General'
    const secret=/password|secret|token|api[ _-]?key/i.test(f.key)
    const help=secret?'Sensitive value. Keep this private.':
      /max.*player|player.*max/.test(key)?'Maximum simultaneous players.':
      /port$/.test(key)?'Listening port. Match the server connection settings.':
      /view distance|view radius/.test(key)?'Larger distances increase server workload.':
      /motd|server description/.test(key)?'Message shown to players in the server list.':
      /^pvp$/.test(key)?'Allow players to damage one another.':
      /server name|public name/.test(key)?'Name shown to players when browsing servers.':
      f.kind==='null'||/[\r\n]/.test(f.value)?'Use Raw to edit this value.':''
    return {title,section,secret,help}
  }
  function renderDocument(stage,doc,mode,update,report,p){
      if(mode==='Generated'){
        const fields=doc.fields||doc.previewFields||parse(doc)
        delete doc.previewFields
        const size=36
        const view=fieldViews.get(doc)||{query:'',start:0,top:0}
        fieldViews.set(doc,view)
        let matches
        const entries=fields.map(f=>({f,...settingInfo(f)}))
        const sections=[...new Set(entries.map(e=>e.section))]
        const badge=typeof icon==='function'?icon(p.id):''
        stage.innerHTML='<div class="cfgIdentity">'+badge+'<strong>'+esc(gameLabels[p.id]||p.name)+'</strong><span>'+esc(p.prefix)+' · '+esc(doc.file)+'</span></div>'+
          '<div class="edfind cfgSearch"><input type="search" aria-label="Find setting" placeholder="Search settings"><select aria-label="Settings section"><option value="">All sections</option></select>'+action('previousPage','‹')+'<span></span>'+action('nextPage','›')+'</div><div class="edgrid cfgSettings"></div>'
        const grid=stage.querySelector('.edgrid'),[prev,next]=stage.querySelectorAll('button'),group=stage.querySelector('select')
        for(const section of sections)group.add(new Option(section,section))
        group.value=sections.includes(view.section)?view.section:''
        prev.setAttribute('aria-label','Previous settings page')
        next.setAttribute('aria-label','Next settings page')
        const find=stage.querySelector('input')
        find.value=view.query
        grid.onscroll=()=>{if(grid.isConnected)view.top=grid.scrollTop}
        function page(start,top=0){
          start=Math.max(0,Math.min(start,Math.floor((matches.length-1)/size)*size))
          view.start=start
          prev.disabled=!start
          next.disabled=start+size>=matches.length
          prev.onclick=()=>page(start-size)
          next.onclick=()=>page(start+size)
          stage.querySelector('.edfind span').textContent=matches.length?(start+1)+'–'+Math.min(matches.length,start+size)+' / '+matches.length:'0 results'
          const fragment=document.createDocumentFragment()
          if(!matches.length){
            const message=document.createElement('p')
            message.textContent=fields.length?'No matching settings. Try another section or search term.':window.eccLan?'No browser-editable settings. Check this file on the host.':'No editable settings found. Use Raw to add entries.'
            fragment.append(message)
          }
          let last
          for(const {f,title,section,help,secret} of matches.slice(start,start+size)){
            if(last!==section){
              const heading=document.createElement('h3')
              heading.textContent=last=section
              fragment.append(heading)
            }
            const label=document.createElement('label'),input=document.createElement('input')
            const copy=document.createElement('span')
            copy.innerHTML='<strong>'+esc(title)+'</strong><code>'+esc(f.key)+'</code>'+(help?'<small>'+esc(help)+'</small>':'')
            label.append(copy,input)
            fragment.append(label)
            const original=String(doc.changes?.get(f.id)??f.value)
            const toggle=!secret&&f.kind!=='string'&&/^(true|false|on|off|yes|no)$/i.test(original)
            input.setAttribute('aria-label',f.key)
            if(toggle){
              input.type='checkbox'
              input.setAttribute('role','switch')
              input.checked=/^(true|on|yes)$/i.test(original)
            }else{
              if(secret){input.type='password';input.autocomplete='new-password'}
              input.value=original
            }
            input.dataset.tip=help||f.kind||'Setting'
            if(f.kind==='null'||/[\r\n]/.test(f.value)){input.disabled=true;input.dataset.tip='Edit in Raw mode'}
            input.oninput=()=>{
              let value=input.value
              if(toggle){
                const pair=/^(on|off)$/i.test(original)?['off','on']:/^(yes|no)$/i.test(original)?['no','yes']:['false','true']
                value=pair[Number(input.checked)]
                if(original===original.toUpperCase())value=value.toUpperCase()
                else if(/^[A-Z]/.test(original))value=value[0].toUpperCase()+value.slice(1)
              }
              if(!doc.fields&&((f.kind==='number'&&!/^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(value))||
                 (f.kind==='option'&&/[,()"\s]/.test(value)))){
                input.setAttribute('aria-invalid','true')
                input.onblur=()=>{
                  input.value=f.value
                  input.removeAttribute('aria-invalid')
                  report('Invalid value reverted. Use Raw for advanced syntax.')
                }
                return report('Enter a valid value before leaving this setting.')
              }
              input.onblur=null
              input.removeAttribute('aria-invalid')
              if(doc.fields){
                if(f.value===value)doc.changes.delete(f.id)
                else doc.changes.set(f.id,value)
              }else{
                f.value=value
                const v=f.encode(value)
                const delta=v.length-(f.end-f.at)
                doc.draft=doc.draft.slice(0,f.at)+v+doc.draft.slice(f.end)
                if(delta)for(const other of fields)if(other.at>f.at){other.at+=delta;other.end+=delta}
                f.end+=delta
              }
              update()
            }
          }
          // A fresh grid already starts at zero. Setting scrollTop forces layout.
          const replacing=grid.hasChildNodes()
          grid.replaceChildren(fragment)
          view.top=top
          if(replacing||top)grid.scrollTop=top
        }
        function filter(){
          view.query=find.value
          view.section=group.value
          const needle=view.query.trim().toLowerCase()
          matches=entries.filter(e=>(!group.value||e.section===group.value)&&
            (!needle||[e.section,e.f.key,e.title,e.help].join(' ').toLowerCase().includes(needle)))
          matches.sort((a,b)=>a.section.localeCompare(b.section))
        }
        find.oninput=group.onchange=()=>{filter();page(0)}
        filter()
        page(view.start,view.top)
        return
      }
      stage.innerHTML='<div class="edfind"><input type="search" aria-label="Find in file" placeholder="Find in file">'+action('next','Find next')+'<span></span></div><div class="edcode"><pre class="edlines"></pre><pre class="edcolor" aria-hidden="true"></pre><textarea aria-label="Raw file" wrap="off" spellcheck="false"></textarea></div>'
      const area=stage.querySelector('textarea'),ink=stage.querySelector('.edcolor'),lines=stage.querySelector('.edlines'),find=stage.querySelector('input')
      // Bound native textarea layout. The tab retains the complete draft across pages.
      const paged=doc.draft.length>65536&&!doc.fullRaw
      let begin=0,end=doc.draft.length,firstLine=1,previous,forward
      function loadRange(at,through=at){
        const text=doc.draft
        begin=0;end=text.length;firstLine=1
        if(paged){
          let row=1
          for(let i=text.indexOf('\n');i>=0;i=text.indexOf('\n',i+1)){
            row++
            if(row-firstLine>=180||i-begin>12000){
              if(i>=at&&i+1>=through){end=i+1;break}
              if(i<at){begin=i+1;firstLine=row}
            }
          }
          previous.disabled=!begin
          forward.disabled=end===text.length
          doc.rawOffset=begin
        }
        area.value=text.slice(begin,end)
        area.scrollTop=0
        color()
      }
      if(paged||doc.fullRaw){
        const bar=document.createElement('div')
        bar.className='edfind'
        bar.innerHTML=(paged?action('prior','Previous')+action('forward','Next page'):'')+action('full',paged?'Full file':'Paged view')
        stage.insertBefore(bar,area.parentElement)
        if(paged){
          previous=bar.querySelector('[data-action=prior]')
          forward=bar.querySelector('[data-action=forward]')
          previous.onclick=()=>loadRange(Math.max(0,begin-1))
          forward.onclick=()=>loadRange(end)
        }
        bar.querySelector('[data-action=full]').onclick=()=>{
          doc.fullRaw=!doc.fullRaw
          renderDocument(stage,doc,mode,update,report,p)
        }
      }
      let starts=[0],lineCount=0
      function rowAt(at){
        let lo=0,hi=starts.length
        while(lo+1<hi){const mid=(lo+hi)>>1;if(starts[mid]<=at)lo=mid;else hi=mid}
        return lo
      }
      function position(){
        const at=area.selectionStart,row=rowAt(at)
        stage.querySelector('span').textContent='Ln '+(row+firstLine)+' · Col '+(at-starts[row]+1)
      }
      function sync(){ink.scrollLeft=area.scrollLeft;ink.scrollTop=lines.scrollTop=area.scrollTop}
      function color(){
        if(!stage.contains(area))return
        const text=area.value
        starts=[0]
        let large=paged||text.length>65536
        for(let i=text.indexOf('\n');i>=0;i=text.indexOf('\n',i+1)){
          if(i-starts.at(-1)>2048)large=true
          starts.push(i+1)
        }
        large ||= text.length-starts.at(-1)>2048
        area.style.color=large?'#dce5f5':''
        if(large){if(ink.hasChildNodes())ink.replaceChildren()}
        else highlight(text,ink)
        if(paged||lineCount!==starts.length){
          lineCount=starts.length
          lines.textContent=starts.map((_,i)=>i+firstLine).join('\n')+'\n'
        }
        sync();position()
      }
      let frame
      area.oninput=()=>{
        doc.draft=doc.draft.slice(0,begin)+area.value+doc.draft.slice(end)
        end=begin+area.value.length
        update()
        cancelAnimationFrame(frame)
        frame=requestAnimationFrame(color)
      }
      area.onscroll=sync
      area.onkeyup=area.onclick=position
      area.onkeydown=e=>{
        if(e.ctrlKey&&e.key.toLowerCase()==='f'){e.preventDefault();find.focus();find.select()}
        if(e.key==='Tab'&&!e.shiftKey){e.preventDefault();area.setRangeText('  ',area.selectionStart,area.selectionEnd,'end');area.oninput()}
      }
      function next(){
        const needle=find.value.toLowerCase(),hay=doc.draft.toLowerCase()
        if(!needle)return find.focus()
        let at=hay.indexOf(needle,begin+area.selectionEnd)
        if(at<0)at=hay.indexOf(needle)
        if(at<0)return report('No matches')
        if(at<begin||at+needle.length>end)loadRange(at,at+needle.length)
        at-=begin
        area.focus();area.setSelectionRange(at,at+needle.length)
        area.scrollTop=(rowAt(at)-1)*parseFloat(getComputedStyle(area).lineHeight)
        position();update()
      }
      stage.querySelector('[data-action=next]').onclick=next
      find.onkeydown=e=>{if(e.key==='Enter')next()}
      loadRange(Math.min(doc.rawOffset||0,Math.max(0,doc.draft.length-1)))
  }
  // Only the approved key/value projection enters the LAN text editor. Raw
  // server files, paths and history never leave the desktop.
  window.renderLanConfig=(body,p,call)=>{
    // The shared close review needs the same profile-owned workspace on LAN.
    // Retain only approved projections, never the host's raw file or paths.
    const state=p.editor??={docs:[],drafts:{},s:{}}
    const files=state.workspace?.projections??new Map()
    async function projected(op,profile,payload={}){
      if(op==='list'){
        const result=await call('list')
        const listed=new Set(result.files.map(f=>f.fileId))
        for(const id of files.keys())if(!listed.has(id))files.delete(id)
        for(const file of result.files){
          if(files.get(file.fileId)?.name!==file.name)files.set(file.fileId,{...file,folder:''})
        }
        return {files:result.files.map(file=>files.get(file.fileId))}
      }
      const {fileId,revision}=payload,file=files.get(fileId)
      if(!file)throw Error('Refresh the file list.')
      if(op==='read'){
        const data=await call('read',{fileId})
        file.fields=data.fields
        file.revision=data.revision
      }else if(!['save','parse'].includes(op)||revision!==file.revision){
        throw Object.assign(Error('File changed. Reload before continuing.'),{stale:true})
      }
      const edits=new Map(payload.changes?.map(c=>[c.id,c.value]))
      const raw=payload.text?.replace(/\r\n?/g,'\n').trimEnd().split('\n')
      if(raw&&!edits.size&&raw.length!==file.fields.length)throw Error('Keep every setting in its original order.')
      const fields=file.fields.map((f,i)=>{
        let value=edits.get(f.id)??f.value
        if(raw&&!edits.size){
          if(!raw[i].startsWith(f.key+'='))throw Error('Keep each setting in its original order and edit only the value after =.')
          value=raw[i].slice(f.key.length+1).trim()
        }
        if(!value||(/^(true|false)$/i.test(f.value)?!/^(true|false)$/i.test(value):
          /^[a-z]+$/i.test(f.value)?!/^[a-z]+$/i.test(value):!/^(?:\d+(?:\.\d*)?|\.\d+)$/.test(value)))
          throw Error('Check the value for '+f.key+'.')
        return {...f,value}
      })
      const changes=fields.flatMap((f,i)=>f.value===file.fields[i].value?[]:[{id:f.id,value:f.value}])
      if(op==='save'&&changes.length){
        if(changes.length>100)throw Error('Edit up to 100 settings at once.')
        const saved=await call('save',{fileId,revision,changes})
        file.revision=saved.revision
        file.fields=fields
      }
      const text=fields.map(f=>f.key+'='+f.value).join('\n')
      return {document:{...file,text,encoding:'Approved settings only',fields:file.fields,
        pending:new Map(changes.map(c=>[c.id,c.value]))}}
    }
    body.classList.add('eccEditor')
    nativeConfigEditor(body,p,state,message=>record(message,'INFO',p.name),projected)
    state.workspace.projections=files
  }
  function nativeConfigEditor(body,p,state,log,request=window.configRequest){
    const scoped=!!window.eccLan
    const workspace=state.workspace??={tabs:new Map(),files:[],active:null}
    const {tabs}=workspace
    body.classList.add('cfg','nativeCfg')
    body.innerHTML='<div class="cfgExplorer"><div class="cfgHeader">Explorer'+action('scan','Refresh')+'</div><input type="search" aria-label="Filter config files" placeholder="Filter files"><div class="cfgFiles"></div></div>'+
      '<div class="cfgWork"><div class="cfgTabs"></div><div class="edbar"><span class="cfgPath"></span>'+action('raw','Raw')+action('fields','Generated')+action('history','History')+action('reset','Reload')+action('save','Save',true)+'</div><div class="edstage"></div><div class="edstatus"><output role="status"></output><span></span></div></div>'
    const q=s=>body.querySelector(s),btn=k=>q('[data-action="'+k+'"]')
    if(scoped){
      btn('history').hidden=true
      btn('raw').dataset.tip='Edit approved settings as text. Full files stay on the host.'
    }
    const list=q('.cfgFiles'),filter=q('.cfgExplorer input'),stage=q('.edstage'),output=q('output')
    const path=f=>[f.folder,f.name].filter(Boolean).join('\\')
    const dirty=doc=>doc.draft!==doc.text||!!doc.changes?.size
    const payload=doc=>({fileId:doc.fileId,revision:doc.revision,text:doc.draft,
      changes:Array.from(doc.changes||[],([id,value])=>({id,value}))})
    // LAN status revisions also change with players and uptime. Only the
    // saved configuration identity belongs to a file read or write.
    const profileKey=()=>JSON.stringify([p.prefix,scoped?p.lan?.configRevision:p.setup?.revision])
    const stale=()=>Object.assign(Error('Profile or file changed. Review your draft and reload the file.'),{stale:true})
    async function checked(op,params,target){
      const key=profileKey()
      if(op!=='read'&&target&&target.profileKey!==key)throw stale()
      const result=await request(op,p,params)
      if(profileKey()!==key)throw stale()
      if(op==='read'||op==='save'){
        const d=result.document
        if(!d?.revision||d.fileId!==target.fileId||d.name!==target.name||(d.folder||'')!==(target.folder||''))throw stale()
        return {document:{...d,profileKey:key}}
      }
      return result
    }
    let confirm=''
    const report=text=>{output.textContent=output.dataset.tip=text}
    function empty(parent,message){
      const line=document.createElement('div')
      line.className='cfgEmpty'
      line.textContent=message
      parent.append(line)
    }
    function drawFiles(){
      const needle=filter.value.toLowerCase()
      list.replaceChildren()
      for(const file of workspace.files){
        if(!path(file).toLowerCase().includes(needle))continue
        const b=document.createElement('button')
        b.className='cfgFile'
        b.fileId=file.fileId
        b.dataset.ext=file.name.split('.').pop().toLowerCase()
        b.dataset.tip=path(file)
        b.setAttribute('aria-current',String(workspace.active===file.fileId))
        const title=document.createElement('span'),folder=document.createElement('small')
        title.textContent=file.name
        folder.textContent=file.folder
        b.append(title,folder)
        b.onclick=()=>open(file)
        list.append(b)
      }
      if(!list.childElementCount)empty(list,workspace.busy?'Working…':needle?'No matches':'No files found')
    }
    function drawTabs(){
      const row=q('.cfgTabs')
      row.replaceChildren()
      for(const doc of tabs.values()){
        const b=document.createElement('button')
        b.className='cfgTab'
        b.dataset.ext=doc.name.split('.').pop().toLowerCase()
        b.dataset.tip=path(doc)
        b.setAttribute('aria-current',String(workspace.active===doc.fileId))
        const close=document.createElement('span')
        close.dataset.close=''
        close.dataset.tip='Close file'
        close.setAttribute('aria-label','Close file')
        close.textContent='×'
        b.append(doc.name+(dirty(doc)?' • ':''),close)
        b.onclick=e=>{
          if(e.target!==close)return open(doc)
          if(dirty(doc)&&confirm!=='close:'+doc.fileId){
            confirm='close:'+doc.fileId
            return report('Close '+doc.name+' again to discard unsaved changes.')
          }
          tabs.delete(doc.fileId)
          if(doc.fileId===workspace.active)workspace.active=tabs.keys().next().value??null
          paint()
        }
        row.append(b)
      }
      row.querySelector('[aria-current=true]')?.scrollIntoView({block:'nearest',inline:'nearest'})
    }
    function paint(message,preserve=false,scanOnly=false){
      confirm=''
      drawFiles()
      // A scan only enumerates files. It must not replace keyboard-focused
      // tabs or scroll the selected tab into view over the user's position.
      if(!scanOnly)drawTabs()
      const doc=tabs.get(workspace.active)
      if(preserve&&doc&&stage.rendered===doc){
        btn('save').disabled=!dirty(doc)
        q('.edstatus span').textContent=[doc.encoding,doc.eol].filter(Boolean).join(' · ')
        report(message)
        return
      }
      stage.rendered=doc
      const name=q('.cfgPath')
      name.dataset.tip=name.textContent=doc?path(doc):p.profile
      for(const k of ['raw','fields','history','reset','save'])btn(k).disabled=!doc
      btn('fields').setAttribute('aria-pressed',String(doc?.mode==='Generated'))
      btn('raw').setAttribute('aria-pressed',String(doc?.mode==='Raw'))
      stage.replaceChildren()
      stage.classList.remove('edgrid')
      q('.edstatus span').textContent=doc?[doc.encoding,doc.eol].filter(Boolean).join(' · '):p.prefix
      if(!doc){
        empty(stage,workspace.files.length?'Select a file in Explorer.':'Check your server folder and config path in Server Manager, then refresh.')
        report(message||'Choose a configuration file')
        return
      }
      const update=()=>{
        confirm=''
        window.eccFeedback?.(q('.edstatus'),null)
        if(btn('save').disabled===dirty(doc))drawTabs()
        btn('save').disabled=!dirty(doc)
        report(dirty(doc)?'Unsaved changes':'On disk')
      }
      renderDocument(stage,doc,doc.mode,update,report,p)
      update()
      if(message)report(message)
    }
    // Closing a floating window preserves its open drafts and in-flight request.
    workspace.paint=paint
    workspace.body=body
    workspace.setBusy=(busy,label)=>{
      workspace.busy=busy
      q('.cfgExplorer').inert=q('.cfgTabs').inert=q('.edbar').inert=stage.inert=busy
      if(label)report(label)
    }
    async function perform(label,operation){
      if(workspace.busy)return
      const trace=editorTrace('Config Editor',p,label)
      const feedback=editorFeedback(body,'Save configuration',workspace)
      let failure
      if(label==='Save')feedback('pending','Waiting for the host to confirm the file write.')
      else feedback(null)
      const resume=body.contains(document.activeElement)?document.activeElement:null
      const revision=p.setup?.revision
      const scanning=label==='Scan'
      workspace.setBusy(true,label+'…')
      let message,preserve=scanning||(!scoped&&label==='Save'&&tabs.get(workspace.active)?.mode==='Raw')
      try{message=await operation();trace.context('Received the configuration result.')}
      catch(err){failure=err;trace.fail();trace.context('Retained the current editor view.');message=label+' failed · '+err.message;preserve=true}
      finally{
        try{
          workspace.setBusy(false)
          workspace.paint(message,preserve,scanning)
          if(label==='Save'){
            if(failure)feedback(failureState(failure),'Draft retained. Check the file on the host before retrying.',failure)
            else feedback('complete','The host confirmed the saved configuration.')
          }
          if(resume&&workspace.body===body&&body.isConnected&&revision===p.setup?.revision&&document.activeElement===document.body){
            const target=scanning&&resume.fileId?[...list.children].find(b=>b.fileId===resume.fileId):resume
            if(target&&(scanning?body:stage).contains(target))target.focus({preventScroll:true})
          }
        }catch(error){trace.fail();throw error}
        finally{trace.finish()}
      }
    }
    function scan(){
      return perform('Scan',async()=>{
        const {files}=await checked('list')
        workspace.files=files
        return files.length?files.length+' files found · Reload to reread an open file':'No editable files found'
      })
    }
    function open(file,reload=false){
      const fileId=file.fileId
      if(tabs.has(fileId)&&!reload){workspace.active=fileId;paint();return}
      return perform('Read',async()=>{
        const {document:d}=await checked('read',{fileId},file)
        const text=d.text.replace(/\r\n?/g,'\n')
        tabs.set(fileId,{...d,file:d.name,text,draft:text,mode:scoped?'Generated':'Raw',changes:scoped?new Map():null})
        workspace.active=fileId
        return 'Loaded from disk'
      })
    }
    function save(){
      const doc=tabs.get(workspace.active)
      if(!doc||!dirty(doc)||workspace.busy)return
      return perform('Save',async()=>{
        const {document:d}=await checked('save',payload(doc),doc)
        const saved=d.text.replace(/\r\n?/g,'\n')
        if(!scoped&&!doc.changes?.size&&saved!==doc.draft)throw Object.assign(Error('Stored text differs. Draft retained. Reload to check disk.'),{stale:true})
        Object.assign(doc,d,{text:saved,draft:saved,fields:scoped?d.fields:null,changes:scoped?new Map():null,mode:scoped?doc.mode:'Raw'})
        log('Configuration saved to disk')
        return 'Saved to disk · No server backup created · Changes may require a restart'
      })
    }
    btn('history').onclick=async()=>{
      if(scoped)return
      const doc=tabs.get(workspace.active)
      if(!doc||workspace.busy)return
      if(dirty(doc))return report('Save or reload your edits before opening history.')
      const dialog=document.createElement('dialog')
      dialog.className='cfgHistory'
      dialog.setAttribute('aria-label','Configuration history')
      dialog.innerHTML='<header><strong>Configuration history</strong><span></span></header>'+
        '<section class="cfgVersions" aria-label="Change records"></section>'+
        '<section class="cfgReview"><strong>Change details only</strong><p role="status"></p>'+
        '<small>ECC keeps no copies of your server files. Older entries are read-only. You cannot restore files here.</small></section>'+
        '<footer><button type="button" autofocus>Close</button></footer>'
      dialog.querySelector('header span').textContent=p.prefix+' / '+doc.name
      const versions=dialog.querySelector('.cfgVersions'),result=dialog.querySelector('p')
      body.append(dialog)
      dialog.querySelector('footer button').onclick=()=>dialog.close()
      dialog.onclose=()=>dialog.remove()
      dialog.showModal()
      const trace=editorTrace('Config Editor',p,'history')
      dialog.setAttribute('aria-busy','true')
      workspace.setBusy(true)
      result.textContent='Checking change records…'
      try{
        const {document:data}=await checked('history',{fileId:doc.fileId,revision:doc.revision},doc)
        trace.context('Checked configuration history without changing the file.')
        if(!dialog.open)return
        const dates=new Intl.DateTimeFormat(undefined,{dateStyle:'medium',timeStyle:'medium'})
        for(const item of data.items){
          const record=document.createElement('article')
          record.className='cfgRevision'
          const title=document.createElement('strong'),summary=document.createElement('small')
          title.textContent=dates.format(new Date(item.utc))+' · '+item.reason+' · '+item.actor
          summary.textContent=item.summary
          record.append(title,summary)
          versions.append(record)
        }
        result.textContent=(data.items.length?'ECC records who edited this file, when and what changed. Setting values stay hidden.':'No change records for this file.')+
          (data.skipped?' Some records could not be read.':'')
      }catch(err){
        trace.fail()
        trace.context('Retained the editor view. Check the file before retrying.')
        if(dialog.open){
          result.dataset.error='true'
          result.textContent=err.message
          report(err.message)
        }
      }finally{
        dialog.removeAttribute('aria-busy')
        workspace.setBusy(false)
        trace.finish()
      }
    }
    filter.oninput=drawFiles
    btn('scan').onclick=scan
    btn('save').onclick=save
    btn('reset').onclick=()=>{
      const doc=tabs.get(workspace.active)
      if(dirty(doc)&&confirm!=='reload'){confirm='reload';return report('Reload again to discard unsaved changes.')}
      open(doc,true)
    }
    btn('raw').onclick=()=>{
      const doc=tabs.get(workspace.active)
      if(doc.mode==='Raw')return
      perform('Switch to Raw',async()=>{
        if(doc.changes?.size){
          const {document:d}=await checked('parse',payload(doc),doc)
          doc.draft=d.text.replace(/\r\n?/g,'\n')
        }
        Object.assign(doc,{fields:null,changes:null,mode:'Raw'})
      })
    }
    btn('fields').onclick=()=>{
      const doc=tabs.get(workspace.active)
      if(doc.draft.length>65536)return report('Large file · Use Raw mode')
      if(doc.mode==='Generated')return
      if(scoped)return perform('Generate fields',async()=>{
        const {document:d}=await checked('parse',payload(doc),doc)
        Object.assign(doc,{fields:d.fields,changes:d.pending,draft:doc.text,mode:'Generated'})
      })
      // Exact source edits use the same revision and validation path as Raw.
      if(/\.(json|ya?ml)$|^(?:adminlist|permittedlist|bannedlist|admins)\.txt$|^PalWorldSettings\.ini$/i.test(doc.file)||
         (/\.txt$/i.test(doc.file)&&!/^\s*[^#;\s][^=\n]*[=:]/m.test(doc.draft))||
         (p.id==='dz'&&/\.xml$/i.test(doc.file))){
        try{doc.previewFields=parse(doc)}catch{return report('Check syntax or use Raw for complex settings.')}
        if(doc.previewFields.length||!/\.xml$/i.test(doc.file)){
          doc.mode='Generated'
          return paint()
        }
      }
      perform('Generate fields',async()=>{
        const {document:d}=await checked('parse',payload(doc),doc)
        Object.assign(doc,{fields:d.fields,changes:new Map(),mode:'Generated'})
      })
    }
    body.onkeydown=e=>{
      if(e.key==='Escape'&&confirm){
        e.preventDefault()
        confirm=''
        report('Cancelled. Unsaved changes kept.')
        return
      }
      if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='s'){e.preventDefault();save()}
    }
    body.addEventListener('settingsSaved',e=>{
      if(e.detail===p&&workspace.paint===paint)scan()
    })
    paint()
    if(workspace.busy)workspace.setBusy(true,'Working…')
    else if(scoped)scan().then(()=>{if(!workspace.active&&workspace.files.length)open(workspace.files[0])})
    else scan()
  }
  const heapDrafts=new WeakMap(),managerWindows=new WeakMap()
  window.stageLanHeap=(p,revision,patch)=>{
    const current=managerWindows.get(p)
    if(current?.body.isConnected)return current.stage(revision,patch)
    heapDrafts.set(p,{revision,patch})
    return true
  }
  window.renderLanSettings=(body,name,p,log,lan)=>{
    body.classList.add('eccEditor')
    body.editorProfile=p
    const state={lan,s:{...lan.launcher?.settings,...lan.profile?.settings},drafts:{}}
    settings(body,name,p,state,log,()=>{})
  }
  function settings(body,name,p,state,log,refresh){
    const manager=name==='Server Manager',s=state.s
    const lan=state.lan
    const pages=lan&&!lan.owner?[manager?'Overview':'General',...(lan.verify?['Verify']:[])]:
      manager?tabs:['General','Launcher','Connections','Monitoring','Automation','Safety',...(nativeProfiles?Object.keys(advanced):[]),'Verify']
    const draft=state.drafts[name]??={}
    let tab=manager?lan&&!lan.owner?'Overview':'Launcher':'General'
    const val=k=>Object.hasOwn(draft,k)?draft[k]:s[k]
    const pz=nativeProfiles&&p.id==='pz'
    const pzHeap=()=>lan?!lan.launcher?.heapClearOnly:pzHeapSupported(val('executable'),val('launch'))
    const pzHint='Use whole GiB. Leave a field blank to keep that launcher’s default. Clear both to restore its original heap settings. ECC keeps the launch file in its own folder.'
    const pzLocked='Manual and unsupported launchers cannot apply heap overrides. Clear saved values or choose a supported Project Zomboid BAT on the desktop.'
    const automation=k=>Object.hasOwn(lan.profile?.settings||{},k)
    const dirty=()=>Object.keys(draft).length>0
    const editable=k=>automation(k)||!!lan.launcher?.editable
    async function changeLan(action,detail,status){
      if(state.saving)return
      const changes={},summary=[]
      let family
      if(action==='save'){
        const problem=issues()[0]
        if(problem)return status(problem)
        for(const [k,v] of Object.entries(draft)){
          if(!Object.hasOwn(s,k)||!editable(k))return status('Reload to check editing access.')
          const value=typeof v==='boolean'||k==='priority'||v===''?v:Number(v)
          if(value===(s[k]??''))continue
          const source=automation(k)?'manage':'launcher'
          if(family&&family!==source)return status('Save automation separately from launcher settings.')
          family=source
          if(k!=='priority'&&typeof v!=='boolean'&&!(v===''&&['ram','minRam'].includes(k))&&
            (v===''||!Number.isFinite(value)||(!k.startsWith('BlockStartIf')&&!Number.isInteger(value))))
            return status('Check the value for '+k+'.')
          changes[k]=value
          summary.push(k+' → '+(value===''?'Unset':value))
        }
        if(!family)return status('No changes.')
      }
      const reload=detail==='inspect'
      if(!reload&&action!=='save'&&dirty())return status('Save or discard your edits first.')
      const prompt=action==='save'?'Save profile settings for '+p.prefix+'?\n'+summary.join('\n'):
        reload?'Discard your edits and reload the saved settings?':
        detail==='apply'?'Apply a managed copy for '+p.prefix+'? The original stays unchanged.':
        'Restore the original launcher for '+p.prefix+'? Previous copies stay on disk.'
      state.saving=body.inert=true
      const feedback=editorFeedback(body,reload?'Reload settings':'Save profile')
      const revision=family==='manage'?lan.profile.revision:lan.launcher?.revision
      let saved=false
      try{
        if(!reload||dirty()){
          feedback('waiting','Review the proposed changes before continuing.')
          if(!await lan.review(prompt)){feedback('interrupted','Cancelled. Your edits are unchanged.');return}
        }
        if(!reload){
          if(!body.isConnected||revision!==(family==='manage'?lan.profile.revision:lan.launcher?.revision)){
            feedback('stale','The profile changed. Reload it before saving.');return
          }
          feedback('pending','Waiting for the server PC to confirm the change.')
          if(action==='save'){
            await lan.task(family,'update',{revision,changes,...(family==='launcher'?{confirmed:true}:{})})
          }else await lan.task('launcher',detail,{revision:lan.launcher.revision,confirmed:true})
          saved=true
          log('Profile settings saved. Review scheduled operations.')
        }
        feedback('waiting',saved?'Saved. Checking the updated settings.':'Reading the current settings.')
        const next=await lan.read()
        Object.assign(lan,next)
        for(const key of Object.keys(s))delete s[key]
        Object.assign(s,next.launcher?.settings,next.profile?.settings)
        for(const key of Object.keys(draft))delete draft[key]
        paint(saved?'Saved. Review schedules after changing this profile.':'Settings refreshed.')
        feedback('complete',saved?'Saved settings confirmed.':'Current settings loaded.')
      }catch(error){
        status(saved?'Saved. Reload to confirm the current settings.':'Could not confirm changes. Check the host and reload before retrying.')
        feedback(saved?'partial':failureState(error),saved?'Saved. Reload to confirm before making more edits.':'Check the server PC before retrying. Your draft is retained.',error)
      }finally{state.saving=body.inert=false}
    }
    function issues(){
      const problems=[]
      if(draft.minRam===null||draft.ram===null)problems.push('Enter whole GiB from 1 to 512 in Launcher, or clear the RAM field to remove the override.')
      if(pz&&!pzHeap()&&['minRam','ram'].some(k=>Object.hasOwn(draft,k)&&draft[k]!==''&&String(draft[k])!==String(s[k])))problems.push(pzLocked)
      if(!lan&&!String(val('profile')).trim())problems.push('Profile name is missing.')
      if(!lan&&nativeProfiles&&Object.hasOwn(draft,'profile')&&/[\[\]]|^(con|prn|aux|nul|com[0-9]|lpt[0-9])(\.|$)/i.test(String(val('profile')).trim()))
        problems.push('Choose a profile name without square brackets or reserved Windows device names.')
      if(!lan&&(!String(val('directory')).trim()||!String(val('executable')).trim()))problems.push('Set folder and launch file.')
      const numbers=[['capacity','Player limit',Math.max(1,p.players),9999],['port','Game port',1,65535],['poll','Monitor interval',1,300],['cpu','CPU threshold',1,100],['memory','RAM threshold',1,100],['save','Save interval',1,2147483647],['restart','Restart interval',1,2147483647],['warning','Warning',0,1440],['retries','Retry limit',0,50],['idleFirst','Startup timeout',0,10080],['idleEmpty','Empty timeout',0,10080],['restartDelay','Restart delay',0,300]]
      if(val('ram')!=='')numbers.push(['ram','Memory',1,512])
      if(val('minRam')!=='')numbers.push(['minRam','Minimum RAM',1,512])
      if(val('ram')!==''&&Number(val('minRam'))>Number(val('ram')))problems.push('Minimum RAM exceeds maximum RAM. Lower the minimum or raise the maximum.')
      if(hasSecret(val('protocol')))numbers.push(['remote','Connection port',1,65535])
      if(Object.hasOwn(draft,'StartupTimeoutSeconds'))numbers.push(['StartupTimeoutSeconds','Startup timeout',lan?.launcher?.startupMinimum||1,2147483647])
      for(const [key,max] of [['BlockStartIfRamPercentUsed',100],['BlockStartIfFreeRamBelowGB',2147483647]]){
        if(Object.hasOwn(draft,key)&&!(String(val(key)).trim()&&+val(key)>=0&&+val(key)<=max))problems.push('RAM guard must be 0–'+max+'.')
      }
      if(Object.hasOwn(draft,'SaveWaitSeconds'))numbers.push(['SaveWaitSeconds','Save wait',0,600])
      if(Object.hasOwn(draft,'GracefulStopSeconds'))numbers.push(['GracefulStopSeconds','Graceful stop wait',10,480])
      if(p.id==='pw'&&val('RestPollOnlyWhenRunning')===false)
        problems.push('In REST & startup, turn on Poll REST only while running for Palworld.')
      for(const [key,label] of advancedText){
        if(!Object.hasOwn(draft,key))continue
        if(draft[key].length>4096||/[\x00-\x1f]/.test(draft[key]))problems.push(label+' must be a single line up to 4096 characters.')
      }
      if(draft.DesktopJavaPath&&!/^[a-z]:[\\/](?:[^:*?"<>|]+[\\/])?java\.exe$/i.test(draft.DesktopJavaPath))
        problems.push('In Launcher, enter the full local path to java.exe or clear the field to use PATH first, then JAVA_HOME.')
      if(draft.BackupDir&&/(^|[\\/])\.\.([\\/]|$)/.test(draft.BackupDir))
        problems.push('In REST & startup, use a backup folder without parent (..) segments.')
      if(draft.ServerLogSubDir&&/(?:^[\\/]|(^|[\\/])\.\.([\\/]|$)|[:*?"<>|])/.test(draft.ServerLogSubDir))
        problems.push('In Logs, use a relative subfolder without parent segments or wildcards.')
      if(draft.ServerLogFile&&!/^\$LOGFILE$/i.test(draft.ServerLogFile)&&
          (/[\\/:]/.test(draft.ServerLogFile)||!/[.](log|txt)$/i.test(draft.ServerLogFile)))
        problems.push('In Logs, enter only a .log or .txt filename pattern, such as server-*.log.')
      if(draft.ServerLogPath&&!/[.](log|txt)$/i.test(draft.ServerLogPath))
        problems.push('In Logs, choose a path ending in .log or .txt.')
      if(draft.StdinWindowProcessName&&/[\\/:*?"<>|]/.test(draft.StdinWindowProcessName))
        problems.push('In Save & shutdown, enter the window process name without a path or wildcards.')
      for(const [key,label] of structured){
        if(!Object.hasOwn(draft,key))continue
        if(draft[key].length>16384){problems.push(label+' exceeds 16,384 characters.');continue}
        try{
          const data=JSON.parse(draft[key])
          const object=v=>v!==null&&typeof v==='object'&&!Array.isArray(v)
          const tooDeep=(value,level)=>value!==null&&typeof value==='object'&&
            (level>9||Object.values(value).some(child=>tooDeep(child,level+1)))
          if(!object(data))problems.push(label+' must be a JSON object. Use {} for an empty object.')
          else if(tooDeep(data,1))problems.push(label+' exceeds 9 levels. Reduce nested objects and arrays.')
          else if(key==='Other'&&Object.keys(data).some(k=>!/^(?:(?:Custom|X_)[a-z0-9_.-]{0,60}|Metadata|Extensions|Tags)$/i.test(k)))
            problems.push('Other accepts Custom or X_ prefixes with up to 60 letters, numbers, dots, dashes or underscores, plus Metadata, Extensions or Tags.')
          else if(key.endsWith('Commands')&&Object.values(data).some(v=>!object(v)))
            problems.push(label+' requires a JSON object for each command. Check the example below the field.')
        }catch{problems.push(label+' needs a JSON object. Check quotes, commas and braces or use {} to clear it.')}
      }
      for(const [key,label,min,max] of numbers){
        if(lan&&!Object.hasOwn(draft,key))continue
        if(!/^\d+$/.test(val(key))||+val(key)<min||+val(key)>max)problems.push(label+' must be a whole number from '+min+' to '+max+'.')
      }
      if(val('auto')&&+val('warning')>=+val('restart'))problems.push('Restart warning must be shorter than the interval.')
      if(hasSecret(val('protocol'))&&!val('address').trim())problems.push('Set the connection address.')
      else if(hasSecret(val('protocol'))&&/[@/?#\\]/.test(val('address')))problems.push('Use only a host name or IP in Connections. Remove the URL and any credentials.')
      return problems
    }
    function commandHostWarning(){
      if(lan||!nativeProfiles||!hasSecret(val('protocol')))return ''
      const host=String(val('address')||'').toLowerCase()
      return host&&!['localhost','127.0.0.1','::1'].includes(host)
        ?'Server Control requires a local command host. In Connections, set Host to 127.0.0.1, localhost or ::1 on the server PC. Keep the player join address separate.':''
    }
    function checks(){
      if(lan)return []
      const problems=issues()
      const hostWarning=commandHostWarning()
      if(hostWarning)problems.push(hostWarning)
      if(!nativeProfiles&&p.id==='hy'&&!p.downloaded)problems.push('Server files missing. Install them in Hytale Manager.')
      if(val('waiting'))problems.push('Waiting for first launch. Use Server Control and rescan.')
      if(!nativeProfiles&&hasSecret(val('protocol'))&&val('credential')!==val('protocol'))problems.push(val('protocol')+' needs a demo credential.')
      if(!nativeProfiles)for(const doc of state.docs)try{verifyDoc(state,p,doc)}catch(err){problems.push(doc.file+' · '+err.message)}
      return problems
    }
    const field=(k,label,type='text')=>{
      if(lan&&k==='profile')return '<label>'+label+'<input readonly data-guide-key="profile" value="'+esc(p.profile)+'"></label>'
      if(!lan&&k==='DesktopJavaPath'&&p.setup?.protectedFields?.includes(k))return '<div class="edhint">Protected Java path retained. Use the original configuration source.</div>'
      if(lan&&!Object.hasOwn(s,k))return ''
      const value=val(k)??'',attr='data-key="'+k+'"'
      const html=Array.isArray(type)?'<select '+attr+'>'+type.map(o=>'<option '+(value===o?'selected':'')+'>'+o+'</option>').join('')+'</select>':
        type==='check'?'<input type="checkbox" '+attr+' '+(value?'checked':'')+'>':'<input '+attr+' type="'+type+'" value="'+esc(value)+'" '+(k==='profile'?'maxlength="28"':'')+'>'
      return '<label class="'+(type==='check'?'edcheck':'')+'">'+label+html+'</label>'+
        (nativeProfiles&&k==='directory'?action('browse','Browse folder…'):'')
    }
    let maintenanceMessage=''
    let verification={}
    function paint(note=''){
      const nav=body.querySelector('.ednav')
      const scroll=nav&&[nav.scrollLeft,nav.scrollTop]
      if(!lan)s.auto=!!p.auto
      const report=checks(),route=val('protocol'),auth=hasSecret(route),credential=val('credential')===route
      const link=title=>action('open:'+title,title)
      let html=''
      const hint=text=>'<div class="edhint">'+esc(text)+'</div>'
      const extendedField=([key,label,type])=>{
        if(lan&&!Object.hasOwn(s,key))return ''
        if(p.id==='sf'&&key==='SaveMethod')return hint('Satisfactory manages its own autosaves. ECC sends Shutdown without creating a named save.')
        if(p.id==='hy'){
          if(key==='StopMethod')return hint('Hytale shuts down through its owned console. ECC waits for exit without force-closing Java.')
          if(key==='SaveMethod')return hint('Hytale handles saving on graceful shutdown. ECC sends stop without requesting a backup.')
          if(['StdinPreferWindow','StdinWindowProcessName','StdinSaveCommand','StdinStopCommand'].includes(key))return ''
        }
        if(p.setup?.protectedFields?.includes(key))return hint(label+' · Protected value retained on disk.')
        if(key==='StopMethod'&&p.id==='ark')type=['manual',...type]
        const value=val(key)??''
        if(type==='json'){
          return '<label class="edwide">'+esc(label)+' · JSON object'+
            '<textarea class="edextended" data-key="'+key+'" spellcheck="false" rows="6">'+esc(value)+'</textarea></label>'
        }
        if(Array.isArray(type)){
          const index=type.findIndex(v=>v.toLowerCase()===String(value).toLowerCase())
          const current=index<0?'<option disabled selected>'+esc(value||'Profile default')+'</option>':''
          return '<label>'+esc(label)+'<select data-key="'+key+'">'+current+
            type.map((o,i)=>'<option '+(index===i?'selected':'')+'>'+esc(o)+'</option>').join('')+'</select></label>'
        }
        return field(key,label,type)
      }
      const authPanel=()=>auth&&nativeProfiles?
        field('readback','Read server config','check')+hint('Save route edits first. Apply writes to local profile files and supported server configs. Protect these files and backups because they can contain readable secrets. Stop the server before changes. If files are missing, start and stop once, then rescan.')+
        '<label class="edwide">New password or API token<input type="password" autocomplete="new-password" data-secret></label>'+
        action('credentials:inspect','Check setup')+action('credentials:rescan','Rescan & import')+action('credentials:apply','Apply credential',true) : auth?
        hint(credential?'••••••••   ·   '+route+' demo credential configured':'No '+route+' credential set')+
        field('readback','Read server config','check')+action('credential',credential?'Clear demo credential':'Set demo credential')+
        hint('Preview only. No real password is stored or sent.')+action('test','Test simulated connection')+action('scan','Rescan after start'):
        hint(route+' does not use a connection password.')
      if(lan&&tab==='Launcher'){
        const view=lan.launcher
        const forwarding={all:'All profile arguments are forwarded.',partial:'Only numbered arguments are forwarded.',
          none:'The original script ignores profile arguments.',direct:'ECC supplies arguments directly.'}
        html=view?hint('Launcher · '+view.state+' · '+(forwarding[view.forwarding]||'Argument forwarding unverified.'))+
          field('priority','Process priority',priorities)+field('boot','Start with ECC','check')+
          field('minRam','Minimum RAM (GiB)','number')+field('ram','Maximum RAM (GiB)','number')+
          (pz&&('minRam' in s||'ram' in s)?hint(pzHeap()?pzHint:pzLocked):'')+
          hint('Edit paths, credentials and command text on the desktop. Settings apply on the next launch.')+
          (['Pending','Changed'].includes(view.state)?hint('Apply a managed copy or restore the original before starting.'):'')+
          (view.canApply?action('launcher:apply','Apply managed copy',true):'')+
          (view.canRestore?action('launcher:restore','Restore original'):'')+
          (view.canApply&&'ram' in s?hint('After saving heap changes, apply a new managed copy.'):''):
          hint('Launcher settings unavailable. Check the server PC and reload.')
      }else if(lan&&tab==='Overview'){
        html=hint(p.profile+' ['+p.prefix+'] · '+serverState(p)+' · '+(p.players??'—')+' / '+p.capacity+' players')+
          ['Profile Editor','Config Editor','Performance','Server Commands'].map(link).join('')
      }else if(lan&&tab==='Verify'){
        html=lan.verify?'<div class="edwide" data-lan-checks></div>':hint('Verification requires access to server checks.')
      }else if(lan&&['Credentials','Commands','Misc & other','Connections','Files'].includes(tab)){
        html=(tab==='Connections'?field('port','Game port','number'):'')+
          hint('Use the ECC desktop on the server PC for private paths, command routes and credentials.')+
          ['Config Editor','Server Commands'].map(link).join('')
      }else switch(tab){
        case 'Overview':
          html=hint(p.name+' · '+p.profile+' ['+p.prefix+'] · '+(nativeProfiles?serverState(p):p.online?'Running':'Stopped')+' · '+(p.players??'—')+' / '+p.capacity+' players')+
            hint(window.eccLaunchSource({executable:val('executable'),launch:val('launch')})[0]+' · '+val('executable')+' · '+route)+['Profile Editor','Config Editor','Performance','Server Commands'].map(link).join('');break
        case 'General':
          html=field('profile','Profile name')+'<label>Profile ID<input readonly data-guide-key="prefix" value="'+esc(p.prefix)+'"></label>'+
            field('capacity','Player limit','number')+field('port','Game port','number')+field('directory','Server folder')+
            field('priority','Process priority',priorities)+field('boot','Start with ECC','check')+(nativeProfiles?field('config','Config path · optional'):'')+link('Server Manager')
          if(val('priority')==='Realtime')html+=hint('Realtime can starve the operating system. Select a lower priority.')
          if(nativeProfiles&&!lan){
            html+=hint('Save profile sets priority for future launches. Default keeps the Windows launch priority. Applying Default restores tracked baselines.')
            html+=action('applyPriority','Save and apply priority')
          }
          break
        case 'Launcher':
          html=field('launch','Launcher preference',['Managed copy','Original','Manual'])+field('executable','Launch file')+
            (nativeProfiles&&/^(?:java(?:\.exe)?|.+\.jar)$/i.test(val('executable'))?field('DesktopJavaPath','Trusted java.exe · blank uses PATH, then JAVA_HOME'):'')+
            field('directory','Working folder')+
            (p.id==='mc'||pz?field('minRam','Minimum RAM (GiB)','number'):'')+
            (['mc','hy'].includes(p.id)||pz?field('ram','Maximum RAM (GiB)','number'):'')+
            (pz?'<div class="edhint" data-pz-heap></div>':'')+
            (!['mc','hy'].includes(p.id)?field('boot','Start with ECC','check'):'')+
            '<div class="edwide">'+field('args',p.setup?.argsHidden?'Replace saved profile arguments':'Profile arguments')+'</div>'+
            (nativeProfiles&&val('launch')!=='Original'?action('insertPath','Insert path…'):'')+
            (p.setup?.argsHidden?hint('Stored arguments are hidden. Leave blank to keep them. Do not enter passwords or tokens.'):'')+
            '<code class="edhint edcommand"></code>'+(nativeProfiles?
            action('launcher:inspect','Check launcher')+
            action('launcher:apply','Apply managed copy',true)+action('launcher:restore','Restore original'):
            action('original','Restore original')+action('managed','Use managed copy'));break
        case 'Connections':
          html=field('protocol','Command route',protos)+field('address','Host')+field('remote','Connection port','number')+field('port','Game port','number')+(commandHostWarning()?hint(commandHostWarning()):'')+authPanel();break
        case 'Credentials':
          html=field('protocol','Command route',protos)+field('waiting','Await first launch','check')+authPanel();break
        case 'Files':
          html=field('directory','Working folder')+field('executable','Launch file')+(nativeProfiles?field('config','Config path · optional')+hint('Open Config Editor to browse and save files on disk.'):state.docs.map(d=>hint((d.displayPath||d.file)+'   ·   '+(d.draft===d.text?'Preview template':'Draft retained'))).join(''))+link('Config Editor')+(nativeProfiles?'':action('scan','Rescan'))+(p.id==='hy'?link('Hytale Manager'):'');break
        case 'Logs':
          html=hint('Choose a specific file, the newest file or a game session folder. Check Live Logs for duplicate lines when both output capture and file tailing are enabled.')+
            advanced[tab].map(extendedField).join('')+link('Log Explorer');break
        case 'REST & startup':
          html=hint('Zero disables each RAM guard. Use a local backup path or server subfolder. Project Zomboid requires at least 600 seconds for startup.')+
            advanced[tab].map(extendedField).join('');break
        case 'Save & shutdown':
          html=hint('These settings control the saved shutdown sequence. Check the game’s supported console commands and target process before changing them.')+
            advanced[tab].map(extendedField).join('');break
        case 'Commands':
        case 'Misc & other':
          html=hint(tab==='Commands'?'Profile command mappings are separate from the game command catalog. Keep passwords and tokens out of command text.':
            'Additional fields support Custom*, X_*, Metadata, Extensions and Tags. Other existing fields are preserved.')+
            advanced[tab].map(extendedField).join('');break
        case 'Monitoring':
          html=field('monitor','Collect telemetry','check')+field('poll','Interval (seconds)','number')+field('cpu','CPU warning (%)','number')+field('memory','RAM warning (%)','number')+link('Performance')+link('Log Explorer');break
        case 'Automation':
          html=field('boot','Start with ECC','check')+field('auto','Automatic restart','check')+field('restartDelay','Restart delay (sec)','number')+field('useIntervals','Override global intervals','check')+field('restart','Restart every (min)','number')+field('save','Save every (min)','number')+field('warning','Warn before restart (min)','number')+field('idleFirst','No joins after start (min)','number')+field('idleEmpty','Empty after last departure (min)','number')+hint('Zero disables each idle timer. Unknown occupancy prevents idle shutdown. Profile automation changes apply on next launch. Enable interval actions in Global Settings.');break
        case 'Safety':
          html=field('drain','Wait for players','check')+field('retries','Crash retry limit','number')+field('warning','Shutdown warning (min)','number');break
        case 'Verify':
          html=nativeProfiles?
            hint('Checks use the saved profile. Save or discard pending edits before testing.')+
            action('check:settings','Check settings',true)+action('check:files','Check local files')+
            action('check:offline','Reverify profile')+'<div class="edwide" data-results></div>'+
            hint('Optional · Opens one local TCP connection. No password or command is sent.')+
            (auth?action('check:connection','Test local connection'):hint('No TCP endpoint for this route.'))+
            hint(verification.connection?.message||'Connection · Untested')+link('Config Editor')+action('page:Connections','Review connections'):
            hint('Session checks only · files, fields, config syntax and connection setup')+(report.length?report.map(hint).join(''):hint('✓ No profile issues found.'))+action('verify','Run checks',true)+link('Config Editor');break
      }
      if(lan?.owner){
        if(!lan.launcher?.editable)html+=hint('Launcher settings are read only. Stop the server, close desktop editors and reload.')
        if(!lan.profile)html+=hint('Automation settings unavailable. Reload to check the saved profile.')
        if(tab==='Launcher')html+=action('launcher:inspect','Check launcher')
      }
      if(nativeProfiles&&!lan&&['Launcher','Connections','Credentials'].includes(tab))
        html+='<div class="edhint" data-maintenance '+(maintenanceMessage?'':'hidden')+'>'+esc(maintenanceMessage)+'</div>'
      body.innerHTML='<div class="edheading"><strong>'+esc(p.name)+' · '+esc(p.prefix)+'</strong><span class="'+(report.length?'edwarn':'')+'">'+(report.length?report.length+' checks need attention':nativeProfiles?'Profile fields checked':'✓ Preview healthy')+'</span></div>'+
        '<div class="edmain"><div class="ednav">'+pages.map(t=>action('page:'+t,t,t===tab)).join('')+'</div><div class="edgrid">'+html+'</div></div>'+
        '<div class="edfoot"><output role="status"></output>'+action('reset','Discard')+action('save',nativeProfiles?'Save profile':'Save for session',true)+'</div>'
      if(scroll)body.querySelector('.ednav').scrollTo(...scroll)
      const results=body.querySelector('[data-results]')
      if(lan){
        body.querySelector('.edheading span').textContent=lan.owner?'Approved profile settings':'Read only'
        if(lan.owner)body.querySelector('.edfoot output').insertAdjacentHTML('afterend',action('launcher:inspect','Reload'))
        if(tab==='Verify'&&lan.verify)window.eccLan.openChecks(body.querySelector('[data-lan-checks]'),p.prefix)
      }else if(tab==='Launcher')window.launchReference?.(p.id,body.querySelector('.edgrid'))
      if(results)for(const mode of ['offline','settings','files']){
        if(verification[mode])window.renderProfileChecks(results,p,verification[mode])
      }
      function status(text){const out=body.querySelector('output');out.textContent=text;out.dataset.tip=text}
      status(note||(dirty()?'Unsaved draft':lan?'LAN · Server Control uses saved settings':nativeProfiles?'Local profile · Server Control uses saved settings':'Simulation · no disk writes'))
      function syncLan(){
        if(!lan)return
        const source=Object.keys(draft)[0]
        for(const input of body.querySelectorAll('[data-key]')){
          const k=input.dataset.key
          input.disabled=!editable(k)||!!source&&automation(k)!==automation(source)
          if(k==='priority')input.querySelector('option:last-child').disabled=true
        }
        for(const button of body.querySelectorAll('[data-action="launcher:apply"],[data-action="launcher:restore"]'))
          button.disabled=dirty()||!lan.launcher?.editable
        for(const button of body.querySelectorAll('.edfoot [data-action="save"],.edfoot [data-action="reset"]'))button.disabled=!dirty()
      }
      function intervalNote(key){
        if(lan)return 'Check the active interval, global switches and any profile overrides on the server PC.'
        const override=val('useIntervals'),profile=p.setup||{},prefs=window.eccPreferences
        const minutes=n=>Number(n)===1?'1 minute':Number(n)+' minutes'
        const chosen=()=>Number.isInteger(Number(val(key)))&&Number(val(key))>0?
          'Profile override · '+minutes(val(key))+'.':'Enter a positive whole number of minutes for the override.'
        if(key==='save'){
          if(['vh','sf'].includes(p.id))return 'This game manages its own saves.'
          if(profile.profileSaveDisabled)return 'Automatic saves are disabled in the saved game profile.'
          if(nativeProfiles&&!['stdin','rest'].includes(String(val('SaveMethod')).toLowerCase()))
            return 'ECC automatic saves require the stdin or REST save method.'
          if(prefs?.AutoSaveEnabled===false)return 'Automatic saves are off in Global Settings.'
          if(override)return chosen()
          if(profile.profileSaveMinutes)return 'Inherited from the game profile · '+minutes(profile.profileSaveMinutes)+'. This takes priority over Global Settings.'
          return prefs?.AutoSaveIntervalMinutes?'Inherited from Global Settings · '+minutes(prefs.AutoSaveIntervalMinutes)+'.':
            'Global interval unavailable. Check Automations in Global Settings.'
        }
        if(profile.profileRestartDisabled)return 'Scheduled restarts are disabled in the saved game profile.'
        if(!val('auto'))return 'Turn on Automatic restart to use this schedule.'
        if(prefs?.ScheduledRestartEnabled===false)return 'Scheduled restarts are off in Global Settings.'
        if(key==='warning')return !override?'Standard warnings at 60, 30, 15, 10, 5, 2 and 1 minute when applicable.':
          String(val(key))==='0'?'No custom warning.':chosen()
        if(override)return chosen()
        return prefs?.ScheduledRestartHours?'Inherited from Global Settings · '+minutes(prefs.ScheduledRestartHours*60)+'.':
          'Global interval unavailable. Check Automations in Global Settings.'
      }
      function explainFields(){
        if(!window.eccFieldHelp)return
        for(const input of body.querySelectorAll('.edgrid :is([data-key],[data-guide-key],[data-secret])')){
          const key=input.dataset.key||input.dataset.guideKey||'serverCredential'
          const options={}
          if(input.readOnly)options.disabled=lan?'Read only here. Use Profiles on the server PC.':'Read only here. Use Profiles to rename the ID.'
          else if(input.disabled){
            if(lan)options.disabled=!editable(key)?'Locked on the server PC. Check access and pending operations.':
              'Save or discard the current settings group before editing the other group.'
            else if(pz&&['ram','minRam'].includes(key))options.disabled=pzLocked
            else if(val('launch')==='Original')options.disabled='Original uses the vendor launcher. Choose another launch mode to edit overrides.'
            else options.disabled='Choose a managed batch copy or a supported JAR launch to edit heap limits.'
          }
          if(key==='args'&&p.setup?.argsHidden)options.note='Hidden arguments stay intact when left blank. Enter text only to replace them.'
          if(key==='serverCredential')options.note='Apply credential is a separate operation. Save profile does not apply this value.'
          if(key==='StopMethod'&&p.id==='ark')options.note='Manual disables automatic stop and restart commands. Save and exit with the game’s own tools, then verify the server is offline.'
          if(key==='readback')options.note='This saves a preference. Use Rescan & import to read the server configuration now.'
          if(key==='priority')options.note=lan?'Realtime cannot be selected in a browser.':
            'Save affects future launches. Save and apply priority also targets the current owned process.'
          if(key==='StartupTimeoutSeconds'&&p.id==='pz'){
            options.preset='600 seconds'
            options.note=lan?'Browser edits require at least 600 seconds.':'Shorter values still allow 600 seconds for Project Zomboid.'
          }
          if(key==='RestPollOnlyWhenRunning'&&p.id==='pw')options.note='Turn this on before saving Palworld settings.'
          if(key==='ServerLogSubDir'&&val('ServerLogRoot'))options.note='An explicit log root takes precedence for NewestFile.'
          if(key==='CaptureOutput'&&p.id==='vh')options.note='While tailing ValheimUserFolder, ECC turns capture off to protect the game log.'
          if(['save','restart','warning'].includes(key))options.note=intervalNote(key)
          // Leave the accessible name short. The helper adds the explanation as a description.
          const label=input.closest('label')?.firstChild
          if(label?.nodeType===Node.TEXT_NODE)input.setAttribute('aria-label',label.textContent.trim())
          const heap=pz&&['ram','minRam'].includes(key)
          if(heap)options.preset='Launcher default'
          const help=window.eccFieldHelp(input,key,options)
          // Replace generic Minecraft and original-script guidance for PZ.
          const note=help?.querySelector('.efh-note')
          if(note&&heap)note.textContent='The minimum cannot exceed the maximum, including inherited values.'
          if(note&&pz&&key==='launch')note.textContent='Original and Managed copy support RAM overrides on compatible Project Zomboid launchers.'
        }
      }
      function preview(){
        window.eccFeedback?.(body.querySelector('.edfoot'),null)
        if(lan)return syncLan()
        const code=body.querySelector('.edcommand')
        if(!code)return
        const target=String(val('executable')||'').trim()
        const bat=/\.bat$/i.test(target)
        const managed=bat&&val('launch')==='Managed copy'
        const jar=/\.jar$/i.test(target)
        const [kind,label,detail]=window.eccLaunchSource({executable:target,launch:val('launch')})
        const source=pz&&pzHeap()&&val('launch')==='Original'?
          'Original batch · ECC applies RAM overrides from its own launch file on the next start.':kind+'\n'+detail
        const field=body.querySelector('[data-key="args"]')
        field.parentElement.firstChild.textContent=(p.setup?.argsHidden?'Replace · ':'')+label
        const args=p.setup?.argsHidden&&!val('args')?'Stored privately':String(val('args')||'').trim()?'Configured':'None'
        code.textContent=source+'\nProfile arguments · '+args
        for(const button of body.querySelectorAll('[data-action="launcher:apply"],[data-action="launcher:restore"],[data-action="managed"],[data-action="original"]'))button.hidden=!bat
        if(pz)body.querySelector('[data-pz-heap]').textContent=pzHeap()?pzHint:pzLocked
        for(const input of body.querySelectorAll('[data-key="ram"],[data-key="minRam"]')){
          const key=input.dataset.key
          input.disabled=pz?!pzHeap()&&!s[key]&&!val(key):(!managed&&!jar)||val('launch')==='Original'
        }
      }
      preview()
      for(const input of body.querySelectorAll('[data-key]')){
        const k=input.dataset.key
        if(tab==='Launcher'&&val('launch')==='Original'&&['executable','args'].includes(k))input.disabled=true
        input.oninput=()=>{
          // Number inputs report an empty value for unfinished text such as
          // "1e". Preserve that distinction across tabs until corrected.
          const invalidHeap=(k==='minRam'||k==='ram')&&input.validity.badInput
          draft[k]=invalidHeap?null:input.type==='checkbox'?input.checked:input.value
          if(lan&&String(draft[k])===String(s[k]??''))delete draft[k]
          verification={}
          maintenanceMessage=''
          const summary=body.querySelector('[data-maintenance]')
          if(summary)summary.hidden=true
          status(dirty()?lan?'Unsaved draft · Save automation separately from launcher settings.':'Unsaved draft':'No changes.')
          if(['protocol','priority','launch'].includes(k))paint()
          else{
            preview()
            if(lan||['executable','useIntervals','auto','save','restart','warning','ServerLogRoot'].includes(k))explainFields()
          }
        }
      }
      explainFields()
      for(const button of body.querySelectorAll('button[data-action]')){
        button.onclick=async()=>{
          if(state.saving)return
          const [action,detail]=button.dataset.action.split(':')
          const trace=editorTrace(name,p,action)
          trace.context('Handling a request from the active profile editor.')
          try{await handleAction(action,detail,trace)}
          catch(error){trace.fail();throw error}
          finally{trace.finish()}
        }
        async function handleAction(action,detail,trace){
          if(lan&&(action==='save'||action==='launcher'))return changeLan(action,detail,status)
          if(action==='browse')return window.browseProfileFolder(button,body.querySelector('[data-key="directory"]'),status)
          if(action==='insertPath')return window.insertLaunchPath(button,body.querySelector('[data-key="args"]'),val('directory'),status)
          if(nativeProfiles&&action==='check'){
            if(Object.values(state.drafts).some(x=>Object.keys(x).length))return status('Save or discard profile edits first.')
            if(button.disabled||state.checking)return
            state.checking=true
            const current=verification
            const revision=p.setup.revision
            const feedback=editorFeedback(body,'Verify profile')
            const checks=[...body.querySelectorAll('[data-action^="check:"]:enabled')]
            for(const check of checks)check.disabled=true
            status('Checking saved profile…')
            feedback('pending',detail==='connection'?'Testing the selected connection.':'Checking the saved profile on the server PC.')
            try{
              const result=await window.profileMaintenance(p,'verify',detail)
              if(current!==verification||p.setup.revision!==revision){
                if(tab==='Verify')feedback('stale','The profile changed. Verify the current version again.')
                return
              }
              if(detail==='offline'){delete current.settings;delete current.files}
              else if(detail!=='connection')delete current.offline
              current[detail]=result
              if(tab==='Verify'){
                paint(result.status==='attention'?'Review the findings above.':'Check finished.')
                feedback(result.severity==='untested'?'partial':'complete','Review the findings above before starting.')
              }
            }catch(err){
              // Keep the error visible in the editor even when the host has
              // already recorded the specific cause under this request ID.
              if(err?.reported!==true)trace.fail()
              if(current===verification&&tab==='Verify'){
                delete current[detail];paint(err.message)
                feedback(p.setup.revision!==revision?'stale':failureState(err),'Check the saved profile and retry verification.',err)
              }
            }finally{state.checking=false;for(const check of checks)check.disabled=false}
            return
          }
          if(action==='page'){maintenanceMessage='';tab=detail;paint();return}
          if(action==='open'){body.dispatchEvent(new CustomEvent('open-app',{detail}));return}
          if(action==='reset'){
            if(Object.keys(draft).length&&button.textContent==='Discard'){button.textContent='Confirm';status('Discard unsaved edits?');return}
            for(const key of Object.keys(draft))delete draft[key]
            paint('Draft discarded');return
          }
          if(nativeProfiles&&['launcher','credentials'].includes(action)){
            if(Object.values(state.drafts).some(x=>Object.keys(x).length))return status('Save or discard profile edits first.')
            const input=body.querySelector('[data-secret]')
            const secret=detail==='apply'?input?.value:undefined
            if(input&&detail==='apply'&&!secret)return status('Enter a password or token.')
            if(input&&detail==='apply'&&(secret.length>2048||/[\p{Cc}\p{Zl}\p{Zp}]|^\s|\s$/u.test(secret))){
              input.setAttribute('aria-invalid','true')
              input.oninput=()=>input.removeAttribute('aria-invalid')
              input.focus()
              return status('Use up to 2048 characters. Remove control characters and spaces at either end.')
            }
            state.saving=true
            for(const el of editorsFor(p))el.inert=true
            status('Checking local profile…')
            try{
              if(action==='credentials'&&detail==='apply'){
                const revision=p.setup.revision
                const plan=await window.profileMaintenance(p,action,'inspect')
                if(!plan.supported||plan.status==='waiting'||!plan.reviewFields?.length)return status(plan.message)
                const response=await window.eccPatch.ask({
                  title:'Review credential changes',tone:'warning',
                  message:p.profile+' ['+p.prefix+']\n\n'+plan.reviewFields.join('\n')+'\n\n'+
                    (plan.fileReady?'ECC will update the config without a backup and verify the saved fields.':'Only the ECC profile will change. Update the server separately.'),
                  choices:[{value:'cancel',label:'Cancel'},{value:'apply',label:'Apply credential'}]
                })
                if(response!=='apply')return status('Cancelled. No credential was changed.')
                if(p.setup.revision!==revision||!body.isConnected||input.value!==secret)return status('The target or draft changed. Review it again.')
              }
              if(input)input.value=''
              const result=await window.profileMaintenance(p,action,detail,secret)
              maintenanceMessage=[result.argumentMessage,result.message].filter(Boolean).join('\n')
              let redraw=false
              if(detail!=='inspect'){
                verification={}
                for(const key of ['launch','remote','waiting']){
                  if(Object.hasOwn(p.setup,key)&&s[key]!==p.setup[key]){s[key]=p.setup[key];redraw=true}
                }
                notifyEditors(body,p)
              }
              const summary=body.querySelector('[data-maintenance]')
              if(redraw||!summary)paint(result.message)
              else{summary.hidden=false;summary.textContent=maintenanceMessage;status(result.message)}
            }catch(err){trace.fail();status(err.message)}
            finally{state.saving=false;for(const el of editorsFor(p))el.inert=false}
            return
          }
          if(action==='credential'){draft.credential=credential?'':route;paint('Preview credential changed');return}
          if(action==='original'){Object.assign(draft,state.baseline,{launch:'Original'});paint('Original selected · overrides disabled');return}
          if(action==='managed'){draft.launch='Managed copy';paint('Managed copy selected');return}
          if(action==='test'){status(!p.online?'Server offline':checks()[0]||'Simulated connection passed');return}
          if(action==='scan'){if(!p.online&&val('waiting'))return status('Start with Server Control first');draft.waiting=false;paint('Preview files rescanned');return}
          if(action==='verify'){paint(checks()[0]||'Checks passed');return}
          if(action==='save'||action==='applyPriority'){
            const apply=action==='applyPriority'&&nativeProfiles
            const pin={pid:p.pid,started:p.started,revision:p.setup?.revision,gameIdentity:p.gameIdentity}
            const ownerChanged=()=>!p.online||p.pid!==pin.pid||p.started!==pin.started||p.gameIdentity!==pin.gameIdentity||
              !!p.shutdown||!headerStatusFresh(p,serverStatusError,Date.now())
            if(apply&&(!p.online||serverLocked(p)))return status('Wait for a running server with verified ownership, or use Save profile.')
            let outcome='',saveResult
            const issue=issues()[0]
            if(issue)return status(issue)
            const realtime=val('priority')==='Realtime'
            if(realtime||apply){
              const generation=window.eccDraftGeneration?.()
              const decision=await window.eccPatch.ask({title:apply?'Save and apply priority?':'Save Realtime priority?',tone:'warning',
                message:p.profile+' ['+p.prefix+'] · '+val('priority')+(apply?' · PID '+pin.pid+' and owned processes. All changes in this editor will be saved first.':' for future launches.')+
                  (realtime?' Realtime can freeze Windows and prevent other applications from responding.':''),
                choices:[{label:'Cancel',value:'cancel'},{label:apply?'Save and apply':'Save Realtime',value:'confirm',danger:realtime}]})
              if(decision!=='confirm')return
              if(!body.isConnected||state.saving||generation!==window.eccDraftGeneration?.()||pin.revision!==p.setup?.revision||
                 apply&&(serverLocked(p)||ownerChanged()))
                return status('The draft or target changed. Review and confirm again.')
            }
            const touched=Object.keys(draft)
            const edits={}
            if(nativeProfiles){
              for(const key of touched){
                if(key==='args'&&p.setup.argsHidden&&!draft.args.trim())continue
                const number=['capacity','port','poll','cpu','memory','restart','save','warning','retries','idleFirst','idleEmpty','restartDelay','minRam','ram','remote','SaveWaitSeconds','GracefulStopSeconds','StartupTimeoutSeconds','BlockStartIfRamPercentUsed','BlockStartIfFreeRamBelowGB'].includes(key)
                const value=number&&draft[key]!==''?Number(draft[key]):draft[key]
                if(value!==s[key])edits[key]=value
              }
              if(!Object.keys(edits).length&&!apply){
                for(const key of touched)delete draft[key]
                return paint('No changes to save.')
              }
              const connection=['protocol','address','remote']
              if(connection.some(k=>Object.hasOwn(edits,k))){
                edits.protocol=val('protocol')
                edits.address=val('address')
                edits.remote=hasSecret(edits.protocol)?Number(val('remote')):''
              }
              for(const [other,values] of Object.entries(state.drafts)){
                if(other!==name&&Object.keys(edits).some(k=>Object.hasOwn(values,k)))return status('Conflicting draft in '+other+'. Discard one draft before saving.')
                if(other!==name&&p.id==='pw'&&('port' in edits||'capacity' in edits)&&Object.hasOwn(values,'args'))
                  return status('Save or discard the launch arguments in '+other+' before changing the port or slots.')
              }
            }
            const doc=state.docs[0]
            let nextText
            if(!nativeProfiles&&((draft.port!==undefined&&state.portKey)||(draft.capacity!==undefined&&state.cap))){
              if(doc.draft!==doc.text)return status('Resolve the open config draft first.')
              try{
                const changes=parse(doc).filter(f=>f.key===state.cap||f.key===state.portKey).reverse()
                for(const f of changes)doc.draft=doc.draft.slice(0,f.at)+val(f.key===state.cap?'capacity':'port')+doc.draft.slice(f.end)
                verifyDoc(state,p,doc);nextText=doc.draft
              }catch(err){return status(err.message)}
              finally{doc.draft=doc.text}
            }
            if(nativeProfiles){
              state.saving=true
              status('Saving profile…')
              const feedback=editorFeedback(body,'Save profile')
              feedback('pending','Checking the profile revision and saving changes.')
              let partial=false,priorityError
              for(const el of editorsFor(p))el.inert=true
              try{
                if(Object.keys(edits).length)p.setup=await window.updateStoredProfile(p,edits)
                applySavedSettings(state,p,edits)
                if(Object.hasOwn(edits,'config'))doc.displayPath=s.config||doc.file
                if(apply){
                  feedback('waiting','Profile saved. Waiting for the priority change.')
                  try{
                    if(ownerChanged())throw Error('The selected process changed.')
                    const {result}=await window.serverRequest('priority',p,{gameIdentity:pin.gameIdentity,mode:p.setup.priority.replaceAll(' ',''),op:realtime?'ConfirmRealtime':'Apply'})
                    if(ownerChanged())throw Error('The selected process changed.')
                    outcome=result.message
                    if(!result.success){partial=true;trace.fail()}
                  }catch(error){
                    trace.fail()
                    partial=true
                    priorityError=error
                    outcome='Profile saved. Priority change unconfirmed. '+error.message
                  }
                  log(outcome)
                }
              }catch(err){
                trace.fail()
                status('Save failed · '+err.message)
                feedback(failureState(err),'Draft retained. Check the current profile before retrying.',err)
                log(name+' save failed · draft retained')
                return
              }finally{
                state.saving=false
                for(const el of editorsFor(p))el.inert=false
              }
              saveResult=()=>feedback(partial?'partial':'complete',partial?'Profile saved. Confirm the running process priority before retrying.':'Saved settings confirmed.',priorityError)
            }
            if(nextText!==undefined){doc.previous=doc.text;doc.text=doc.draft=nextText}
            for(const key of touched){
              if(!nativeProfiles)s[key]=typeof s[key]==='number'?Number(draft[key]):draft[key]
              delete draft[key]
            }
            p.profile=s.profile=s.profile.trim()
            p.nav.dataset.tip=p.name+' · '+p.profile
            p.capacity=Number(s.capacity)
            if(touched.includes('auto'))p.auto=s.auto
            if(touched.includes('restart')||touched.includes('auto'))p.restart=Date.now()+s.restart*60000
            if(touched.includes('save'))p.save=Date.now()+s.save*60000
            verification={}
            refresh();notifyEditors(body,p);log(name+(nativeProfiles?' · Profile saved locally':' saved in preview'))
            paint(outcome||(nativeProfiles?'Profile saved locally':p.online?'Saved · launch changes need restart':'Saved for this session'))
            saveResult?.()
          }
        }
      }
    }
    body.addEventListener('settingsSaved',e=>{
      if(e.detail!==p)return
      // The draft remains authoritative. Rebuild saved values, then restore
      // location only for the same enabled field. Never copy credential text.
      const grid=body.querySelector('.edgrid')
      const top=grid?.scrollTop
      const active=document.activeElement
      const key=body.contains(active)&&active.dataset.key
      const action=body.contains(active)&&active.dataset.action
      const range=key&&active.selectionStart!=null&&[active.selectionStart,active.selectionEnd,active.selectionDirection]
      const scroll=range&&[active.scrollLeft,active.scrollTop]
      verification={}
      paint(dirty()?'Changes elsewhere · draft retained':'Settings refreshed')
      if(top)body.querySelector('.edgrid').scrollTop=top
      if(!key&&!action)return
      const target=body.querySelector(key?'[data-key="'+CSS.escape(key)+'"]':'[data-action="'+CSS.escape(action)+'"]')
      if(!target||target.disabled||!body.isConnected||body.inert)return
      target.focus({preventScroll:true})
      if(range&&target.value===active.value){
        target.setSelectionRange(...range)
        target.scrollTo(...scroll)
      }
    })
    if(lan&&manager){
      const stage=(revision,patch)=>{
        if(!lan.launcher?.editable||revision!==lan.launcher.revision||state.saving||dirty())return false
        Object.assign(draft,patch)
        tab='Launcher'
        paint('Review the staged Java memory settings and save the profile.')
        return true
      }
      managerWindows.set(p,{body,stage})
      const pending=heapDrafts.get(p)
      heapDrafts.delete(p)
      if(pending){
        if(!stage(pending.revision,pending.patch))paint('Settings changed. Reopen Java & Memory to review the current profile.')
        return
      }
    }
    paint()
  }
  // Keep specialized launchers and the profile's main editor on the same draft.
  window.stageLaunchOptions=(p,patch)=>{
    const state=window.initializePreviewEditor(p)
    if(state.saving)return false
    const drafts=state.drafts
    const keys=Object.keys(patch)
    if(Object.values(drafts).some(d=>keys.some(k=>Object.hasOwn(d,k))))return false
    Object.assign(drafts['Server Manager']??={},patch)
    notifyEditors(null,p)
    return true
  }
  window.renderEditor=(body,name,p,log,refresh)=>{
    const trace=editorTrace(name,p,'Open')
    try{
      mountEditor(body,name,p,log,refresh)
      trace.context('Opened the editor and attached its draft.')
    }catch(error){trace.fail();throw error}
    finally{trace.finish()}
  }
  function mountEditor(body,name,p,log,refresh){
    body.classList.add('eccEditor')
    const state=window.initializePreviewEditor(p)
    body.editorProfile=p
    body.inert=!!state.saving
    if(name==='Config Editor'&&nativeProfiles)nativeConfigEditor(body,p,state,log)
    else if(name==='Config Editor')configEditor(body,p,state,log,refresh)
    else settings(body,name,p,state,log,refresh)
  }
})()

;globalThis.eccScriptTrace?.('finish','editors.js');
