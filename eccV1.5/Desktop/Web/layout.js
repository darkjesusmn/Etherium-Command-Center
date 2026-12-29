;globalThis.eccScriptTrace?.('start','layout.js');
window.eccFieldHelp?.register('layout',{
  layoutServer:{purpose:"Choose whose desktop to customize from the profiles you can see.",rule:"Pick one profile.",blank:"Add a profile if the list is empty.",default:"Current or first profile",example:"Your Minecraft server",effect:"Changes target this profile immediately.",source:"Desktop/Web/layout.js · personalize, Desktop/Host/ProfileChannel.cs · LayoutRequest"},
  layoutSize:{purpose:"Choose a shortcut size you can read comfortably.",rule:"Small 40, Medium 56 or Large 74 pixels.",blank:"Always selected.",default:"Medium",example:"Large for a distant screen",effect:"Preview now. Open the desktop to see it.",source:"Desktop/Web/layout.js · personalize, Desktop/Host/ProfileChannel.cs · LayoutRequest"},
  layoutSnap:{purpose:"Line up shortcuts as you move them.",rule:"On or off.",blank:"Off allows free placement.",default:"On",example:"On for even rows",effect:"Applies when moving icons on this desktop.",source:"Desktop/Web/layout.js · personalize, Desktop/Host/ProfileChannel.cs · LayoutRequest"},
  layoutWallpaper:{purpose:"Choose the background behind your shortcuts.",rule:"Game artwork, Aurora or Midnight.",blank:"Always selected.",default:"Game artwork",example:"Midnight for less detail",effect:"Visible when you open this desktop.",source:"Desktop/Web/layout.js · personalize, Desktop/Host/ProfileChannel.cs · LayoutRequest"},
  layoutControl:{purpose:"Choose whether Server Control appears the first time you open this desktop.",rule:"On or off.",blank:"Off keeps the window closed.",default:"On",example:"Off for a quieter desktop",effect:"Applies on first open each session.",source:"Desktop/Web/layout.js · personalize, Desktop/Host/ProfileChannel.cs · LayoutRequest"},
  layoutTitle:{purpose:"Show the game name over the wallpaper to identify this desktop.",rule:"On or off.",blank:"Off hides the name.",default:"On",example:"On for several games",effect:"Visible when you open this desktop.",source:"Desktop/Web/layout.js · personalize, Desktop/Host/ProfileChannel.cs · LayoutRequest"},
  layoutTool:{purpose:"Choose shortcuts for the tools you use. Hiding one keeps the app installed.",rule:"Check any available tools.",blank:"None checked hides all shortcuts.",default:"All visible",example:"Show Server Manager",effect:"Visible when you open this desktop.",source:"Desktop/Web/layout.js · personalize, Desktop/Host/ProfileChannel.cs · LayoutRequest"}
});
(() => {
  'use strict'
  const layouts=new Map()
  let request
  const id=p=>p.id+'-'+p.prefix
  const layoutKey=p=>window.eccLan?'ecc.lan.layout.'+JSON.stringify([window.eccLan.state.username,p.id,p.prefix]):id(p)
  const log=(level,detail,duration)=>window.eccDiagnostic(level,'Desktop personalization',detail,duration)
  function failure(){
    log('CONTEXT','ECC could not confirm the saved desktop positions. Changes may last only until this window closes.');log('ERROR','Layout storage unavailable. Check Config folder access or browser storage and reopen Desktop personalization.')
    record('Desktop layout storage unavailable. Changes may only last until this window closes.','ERROR','Program')
  }
  async function load(bridge){
    // LAN layouts are local to this account and tab. The host never receives them.
    if(window.eccLan)return
    request=bridge
    const start=performance.now()
    log('DEBUG','Reading profile layouts.')
    try{
      const data=await request('layout.load')
      for(const [key,value] of Object.entries(data.layouts))layouts.set(key,value)
      log('CONTEXT','Loaded saved desktop positions and preferences.')
    }catch{failure()}
    finally{log('PERF','Read profile layouts.',performance.now()-start)}
  }
  function get(p=sim){
    const key=layoutKey(p)
    if(!layouts.has(key)){
      let value
      if(window.eccLan||!nativeProfiles){
        try{value=JSON.parse(window.eccLan?sessionStorage.getItem(key):localStorage.getItem('ecc.layout.'+key))}catch{failure()}
      }
      layouts.set(key,value&&typeof value==='object'&&!Array.isArray(value)?value:{})
    }
    return layouts.get(key)
  }
  async function save(p=sim){
    const start=performance.now()
    log('DEBUG','Saving the changed profile layout.')
    try{
      const key=layoutKey(p), layout=get(p)
      if(window.eccLan)sessionStorage.setItem(key,JSON.stringify(layout))
      else if(nativeProfiles)await request('layout.save',{id:key,layout})
      else localStorage.setItem('ecc.layout.'+key,JSON.stringify(layout))
      log('CONTEXT','Saved the profile layout.')
    }catch{failure()}
    finally{log('PERF','Profile layout save attempt.',performance.now()-start)}
  }
  function reset(p=sim){
    layouts.set(layoutKey(p),{})
    window.eccWindowLayout.reset(p===sim?undefined:p.windows)
    if(p===sim){applyDesktop(p);window.eccCustomize.mount()}
    return save(p)
  }
  function personalize(settingsPage){
    settingsPage.id='personalize'
    log('CONTEXT','Opened desktop personalization')
    settingsPage.innerHTML=`<h2>${ico('settings')} Settings <span> / Desktop customization</span></h2>
      <div class="personal-head"><label>Server desktop <select aria-label="Server desktop"></select></label>
      <button class="primary">Open desktop</button></div>
      <div class="personal-grid"><article><h3>Layout</h3>
      <label>Icon size <select aria-label="Icon size"><option value="small">Small</option><option value="medium">Medium</option><option value="large">Large</option></select></label>
      <div class="personal-example"><span aria-hidden="true">${ico('settings')}</span><output></output></div>
      <label><input type="checkbox"> Snap to grid</label>
      <label>Wallpaper <select aria-label="Wallpaper"><option value="game">Game artwork</option><option value="aurora">Aurora</option><option value="midnight">Midnight</option></select></label>
      <label><input type="checkbox" class="show-control"> Show Server Control on first open</label>
      <label><input type="checkbox" class="show-title"> Show game title</label>
      <button>Auto-arrange icons</button><button>Reset desktop layout</button>
      <p>Reset restores icon visibility, size and placement, plus window positions and sizes for this profile.</p></article>
      <article><h3>Visible shortcuts</h3><div class="personal-tools"></div></article></div>
      <p>${window.eccLan?'Changes last for this browser tab and account.':nativeProfiles?'Changes save automatically in ECC.':'Preview changes save in this browser.'} Drag icons or use Alt + arrow keys on the desktop. Right-click the wallpaper for quick settings.</p>`
    const [picker,size,wallpaper]=settingsPage.querySelectorAll('select')
    const [open,arrange,restore]=settingsPage.querySelectorAll('button')
    const snap=settingsPage.querySelector('input'), list=settingsPage.querySelector('.personal-tools')
    if(!profiles.length){
      settingsPage.querySelector('.personal-head').remove()
      settingsPage.querySelector('.personal-grid').remove()
      settingsPage.querySelector('p').textContent='Add a profile to customize its desktop.'
      return
    }
    for(const profile of profiles)picker.add(new Option(profile.name+' · '+profile.profile,id(profile)))
    picker.value=id(profiles.includes(sim)?sim:profiles[0])
    const guidance=window.eccFieldHelp
    guidance?.(picker,'layoutServer',{note:window.eccLan?'Changes last for this account and browser tab.':'Changes save automatically.'})
    guidance?.(size,'layoutSize')
    guidance?.(snap,'layoutSnap')
    guidance?.(wallpaper,'layoutWallpaper')
    guidance?.(settingsPage.querySelector('.show-control'),'layoutControl')
    guidance?.(settingsPage.querySelector('.show-title'),'layoutTitle')
    function displayPreferences(){
      const p=profiles.find(item=>id(item)===picker.value)
      const layout=get(p)
      const icons=layout.icons={size:'medium',snap:true,positions:{},hidden:[],...layout.icons}
      function update(){
        save(p)
        log('CONTEXT','Updated desktop shortcut preferences')
      }
      wallpaper.value=layout.wallpaper||'game'
      wallpaper.onchange=()=>{layout.wallpaper=wallpaper.value;update()}
      for(const [selector,key] of [['.show-title','title'],['.show-control','control']]){
        const field=settingsPage.querySelector(selector)
        field.checked=layout[key]!==false
        field.onchange=()=>{layout[key]=field.checked;update()}
      }
      size.value=icons.size
      snap.checked=icons.snap
      function previewSize(){
        const example=settingsPage.querySelector('.personal-example')
        const pixels=window.eccCustomize.sizes[size.value]||56
        example.style.setProperty('--example-size',pixels+'px')
        example.querySelector('output').textContent=pixels+' px · '+p.prefix
      }
      previewSize()
      size.onchange=()=>{icons.size=size.value;previewSize();update()}
      snap.onchange=()=>{icons.snap=snap.checked;update()}
      open.onclick=()=>switchDesktop(p)
      arrange.onclick=()=>{icons.positions={};update();switchDesktop(p)}
      restore.textContent='Reset desktop layout'
      restore.onclick=()=>{
        if(restore.textContent!=='Confirm reset'){restore.textContent='Confirm reset';return}
        reset(p);displayPreferences()
      }
      list.replaceChildren()
      for(const [name,glyph] of Object.entries(desktopTools(p))){
        const row=document.createElement('label'), check=document.createElement('input')
        check.type='checkbox'
        check.checked=!icons.hidden.includes(name)
        check.onchange=()=>{
          icons.hidden=icons.hidden.filter(n=>n!==name)
          if(!check.checked)icons.hidden.push(name)
          update()
        }
        row.innerHTML=icon(glyph)
        row.prepend(check)
        row.append(name)
        list.append(row)
      }
      const [first,...peers]=list.querySelectorAll('input')
      if(first)guidance?.(first,'layoutTool',{host:list,peers})?.classList.add('shortcut-guide')
    }
    picker.onchange=displayPreferences
    displayPreferences()
  }
  function applyDesktop(p){
    const prefs=get(p)
    desk.dataset.wallpaper=prefs.wallpaper||'game'
    document.getElementById('gameTitle').hidden=prefs.title===false
    if(!p.layoutOpened){
      p.layoutOpened=true
      if(prefs.control===false)closeTool(control)
    }
  }
  window.eccLayout={get,load,save,reset,personalize,applyDesktop}
})()

;globalThis.eccScriptTrace?.('finish','layout.js');
