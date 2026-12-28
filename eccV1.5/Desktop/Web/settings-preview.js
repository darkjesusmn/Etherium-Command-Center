;globalThis.eccScriptTrace?.('start','settings-preview.js');
// Offline Chrome preview only. The native desktop reads ECC's own settings store.
(() => {
  'use strict'
  // Both the native settings editor and the offline preview use this catalog.
  const palettes=Object.freeze(['ECC Original','Neon Black','Inferno','Discord','TeamSpeak','Mumble','Codex Dark'])
  const legacy=Object.freeze(['High Contrast','Midnight','Dark','Forest','Violet','Graphite','Ocean','Copper','Arctic','Rose'])
  window.eccThemeCatalog=Object.freeze({palettes,legacy})
  if(window.eccProfileStore===true)return
  const key='ecc.preview.settings.v1'
  // Mirror only the public fields from SettingsBridge. Bot and provider secrets
  // never belong in browser storage, even when using simulated services.
  const defaults=Object.freeze({
    Theme:palettes[0],PollIntervalSeconds:2,DebugMode:false,
    AutoSaveEnabled:false,AutoSaveIntervalMinutes:30,
    ScheduledRestartEnabled:false,ScheduledRestartHours:0,
    DesktopStartup:'Dashboard',DesktopMaximized:true,DesktopReduceMotion:false,
    DesktopLogsCollapsed:false,DesktopAiMonitoring:true,DesktopProcessPriority:'Default',
    DesktopNotifyFailures:true,DesktopRecording:false,DesktopMultiDayBudget:false
  })
  const choices={
    Theme:[...palettes,...legacy],
    DesktopStartup:['Dashboard','Performance','Profiles','Operations','Discord','AI Agents','Settings'],
    DesktopProcessPriority:['Default','Normal','Idle','Below normal','Above normal','High']
  }
  function validate(source){
    if(!source||typeof source!=='object'||Array.isArray(source))throw Error('Missing preview settings.')
    const values={...defaults}
    for(const field of Object.keys(defaults)){
      if(!Object.hasOwn(source,field))continue
      const value=source[field]
      if(typeof value!==typeof defaults[field]||(choices[field]&&!choices[field].includes(value)))
        throw Error('Invalid value for '+field+'.')
      values[field]=value
    }
    const {PollIntervalSeconds:poll,AutoSaveIntervalMinutes:save,ScheduledRestartHours:hours}=values
    if(!Number.isInteger(poll)||poll<1||poll>2147483647)throw Error('Discord polling must be 1–2147483647 seconds.')
    if(!Number.isInteger(save)||save<1||save>2147483647)throw Error('Auto-save must be 1–2147483647 minutes.')
    if(!Number.isFinite(hours)||hours<0||hours>35791394||(values.ScheduledRestartEnabled&&hours===0)||(hours>0&&hours<1/3600))
      throw Error('Enter a restart interval above 0 and up to 35791394 hours when enabled.')
    return values
  }
  function read(){
    let raw
    try{raw=localStorage.getItem(key)}
    catch{throw Error('Allow browser storage to load preview settings.')}
    if(raw===null)return {values:{...defaults},revision:'0'}
    try{
      const {values,revision}=JSON.parse(raw)
      if(typeof revision==='string'&&revision)return {values:validate(values),revision}
    }catch{ /* Keep a damaged local record intact. */ }
    throw Error('Browser preview settings could not be read. Check this browser’s local storage.')
  }
  function exchange(op,payload){
    const current=read()
    if(op==='Get')return {...current,defaults:{...defaults}}
    if(op!=='Save')throw Error('Unknown preview settings operation.')
    if(payload.revision!==current.revision)throw Error('Settings changed in another tab. Reload settings before saving.')
    const values=validate({...current.values,...payload.values})
    const revision=crypto.randomUUID()
    try{localStorage.setItem(key,JSON.stringify({values,revision}))}
    catch{throw Error('Could not save browser settings. Check storage permissions and available space.')}
    return {values,revision,defaults:{...defaults}}
  }
  window.settingsRequest=async(op,payload={})=>{
    const start=performance.now()
    const trace=(level,message,duration)=>window.eccDiagnostic?.(level,'Global Settings',message,duration)
    trace('DEBUG','Checking browser preview settings.')
    try{
      // Serialize concurrent tabs when Web Locks are available. This queue never
      // waits for native workers or contacts the host.
      const run=()=>exchange(op,payload)
      const result=navigator.locks?await navigator.locks.request(key,run):run()
      trace('CONTEXT',op==='Save'?'Saved settings in this browser only.':'Loaded browser preview settings.')
      return result
    }catch(error){
      trace('CONTEXT',op==='Save'?'The browser did not confirm saving the new preferences.':'ECC could not load the browser preview settings.');trace('ERROR','Preview settings request failed. Check values, revision and browser storage. Reopen Settings to verify the saved values.')
      throw error
    }finally{
      trace('PERF','Browser preview settings including queue time',performance.now()-start)
    }
  }
})()

;globalThis.eccScriptTrace?.('finish','settings-preview.js');
