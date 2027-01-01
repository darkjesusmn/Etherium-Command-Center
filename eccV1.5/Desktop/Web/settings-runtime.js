;globalThis.eccScriptTrace?.('start','settings-runtime.js');
(() => {
  'use strict'
  const exchange=window.settingsRequest
  const legacy={
    Midnight:['#78baff','#b5a4ff','#060d22'], Dark:['#9cdde8','#ccc0f5','#13171e'],
    'High Contrast':['#23eeff','#ce81ff','#030717'], Forest:['#67f6ba','#bef184','#031b18'],
    Violet:['#bc9bff','#fe8bfa','#180b2c'], Graphite:['#c0d3e0','#a7cafa','#15171c'],
    Ocean:['#49eaff','#68a7ff','#001d32'], Copper:['#ffb47d','#ffd083','#29140e'],
    Arctic:['#c7faff','#c0cfff','#10263b'], Rose:['#ffaac8','#e7a5ff','#2c0c20']
  }
  let applied
  function applyTheme(name){
    if(applied===name)return
    const root=document.documentElement
    if(Object.hasOwn(legacy,name)){
      const [cyan,violet,base]=legacy[name]
      if(name==='High Contrast')root.removeAttribute('data-palette')
      else root.dataset.palette=''
      root.style.setProperty('--palette-base',base)
      root.style.setProperty('--cyan',cyan)
      root.style.setProperty('--violet',violet)
      root.style.backgroundColor=base
    }else{
      const palettes=window.eccThemeCatalog?.palettes||['ECC Original','Neon Black','Inferno','Discord','TeamSpeak','Mumble','Codex Dark']
      for(const key of ['--palette-base','--cyan','--violet','background-color'])root.style.removeProperty(key)
      root.dataset.palette=palettes.includes(name)?name:palettes[0]
    }
    applied=name
    window.dispatchEvent(new Event('ecc-theme-change'))
  }
  if(window.eccLan){
    const lan=window.eccLan
    window.eccPreviewTheme=lan.previewTheme
    const light=matchMedia('(prefers-color-scheme: light)')
    lan.applyTheme=theme=>{
      applyTheme(theme||'ECC Original')
      document.body.classList.toggle('lanLight',theme==='light'||theme==='system'&&light.matches)
    }
    light.addEventListener('change',()=>lan.applyTheme(lan.state?.theme))
    window.eccSettingsReady=lan.ready.then(data=>lan.applyTheme((lan.state||data)?.theme),()=>{})
    return
  }
  window.eccPreviewTheme=name=>{
    if(applied===name)return
    const started=performance.now()
    const trace=(level,text,ms)=>window.eccDiagnostic?.(level,'Appearance',text,ms)
    trace('DEBUG','Switching the desktop palette.')
    try{
      applyTheme(name)
      trace('CONTEXT',name===window.eccPreferences?.Theme?'Restored the saved palette.':'Previewing a palette. Save to keep it.')
    }catch(error){
      trace('ERROR','Unable to apply the palette preview.')
      throw error
    }finally{trace('PERF','Updated palette properties and notified listeners.',performance.now()-started)}
  }
  function apply(values){
    const root=document.documentElement
    applyTheme(values.Theme)
    const changed=root.classList.contains('reduce-motion')!==!!values.DesktopReduceMotion
    root.classList.toggle('reduce-motion',!!values.DesktopReduceMotion)
    if(changed)window.dispatchEvent(new Event('ecc-motion-change'))
    window.eccPreferences=values
  }
  window.settingsRequest=async(op,payload={})=>{
    if(['PickDownloads','OpenDownloads','PickDisabledMods','OpenDisabledMods'].includes(op))return exchange(op)
    const started=performance.now()
    const log=(level,text,ms)=>window.eccDiagnostic?.(level,'Settings runtime',text,ms)
    log('DEBUG','Requesting global preferences for the current desktop.')
    try{
      const result=await exchange(op,payload)
      apply(result.values)
      log('CONTEXT','Applied theme and motion preferences to the workspace.')
      return result
    }catch(error){
      // The host already attached the specific refusal to this request. A second
      // alert here would replace its remedy with a misleading display error.
      log('CONTEXT','ECC could not confirm that global preferences were applied to this desktop.');if(!error?.reported)log('ERROR','Could not retrieve or apply global preferences. Reopen Settings and compare the saved theme and motion options.')
      throw error
    }finally{log('PERF','Settings request and UI application.',performance.now()-started)}
  }
  let timer
  window.eccFailureNotice=()=>{
    if(!window.eccPreferences?.DesktopNotifyFailures)return
    let notice=document.getElementById('failure-notice')
    if(!notice){
      notice=document.createElement('button')
      notice.id='failure-notice'
      notice.setAttribute('role','alert')
      notice.textContent='ECC reported an error · View Program log'
      notice.onclick=()=>{
        if(document.body.classList.contains('collapsed'))document.getElementById('collapse').click()
        showLogs('Program')
        notice.remove()
      }
      document.body.append(notice)
    }
    clearTimeout(timer)
    timer=setTimeout(()=>notice.remove(),6500)
  }
  if(!nativeProfiles)window.eccVerifyFiles=async()=>'Chrome runs the offline preview. Open ECC Desktop to check installed runtimes.'
  window.eccSettingsReady=(async()=>{
    try{
      const {values}=await window.settingsRequest('Get')
      if(window.eccProfilesReady)await window.eccProfilesReady
      if(location.hash||!home.hasAttribute('aria-current')||document.querySelector('dialog[open]'))return
      if(values.DesktopLogsCollapsed&&!document.body.classList.contains('collapsed'))document.getElementById('collapse').click()
      if(values.DesktopStartup!=='Dashboard')Array.from(document.querySelectorAll('nav button')).find(b=>b.dataset.tip===values.DesktopStartup)?.click()
    }catch(error){
      window.eccDiagnostic('CONTEXT','Global Settings','Startup could not load preferences. The desktop remains usable with default settings.')
      if(!error?.reported)record('ECC opened with default preferences. Reopen Settings to check the stored revision before saving.','ERROR','Program')
    }
  })()
})()

;globalThis.eccScriptTrace?.('finish','settings-runtime.js');
