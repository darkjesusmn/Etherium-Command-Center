'use strict'
;globalThis.eccScriptTrace?.('start','context-menus.js');
;(() => {
  // Reuse dashboard commands and their confirmation, process and profile checks.
  const actions=document.getElementById('serverActions')
  const panel=document.createElement('div')
  panel.id='eccContext'
  panel.popover='auto'
  document.body.append(panel)
  const log=(level,detail,ms)=>window.eccDiagnostic?.(level,'Context menus',detail,ms)
  const guarded=run=>{
    if(settingsPage.hidden)run()
    else window.eccSettings.leave(run)
  }
  const collapse=()=>document.getElementById('collapse').click()
  const expand=()=>{if(document.body.classList.contains('collapsed'))collapse()}
  const item=(name,glyph,run)=>button(panel,name,glyph,()=>{
    panel.hidePopover()
    const started=performance.now()
    log('DEBUG','Selected a workspace action.')
    try{
      run()
      log('CONTEXT','Dispatched the selected menu action.')
    }catch(error){
      log('CONTEXT','The menu closed before ECC could confirm the action. It may have started.');log('ERROR','The menu action could not be dispatched reliably. Check the destination view and Journal before retrying.')
      throw error
    }finally{log('PERF','Dispatched context menu action.',performance.now()-started)}
  })
  function position(menu,event,origin){
    const r=origin.getBoundingClientRect()
    const keyboard=!event.clientX&&!event.clientY
    const x=keyboard?r.left:event.clientX, y=keyboard?r.bottom:event.clientY
    const left=Math.max(6,Math.min(x,innerWidth-menu.offsetWidth-8))
    const top=Math.max(6,Math.min(y,innerHeight-menu.offsetHeight-8))
    menu.style.left=left+'px'
    menu.style.top=top+'px'
    menu.scrollTop=0
    menu.querySelector('button:not(:disabled)')?.focus({preventScroll:true})
    menu.onkeydown=e=>{
      if(e.key==='Escape'){
        e.preventDefault()
        menu.hidePopover()
        origin.focus({preventScroll:true})
        return
      }
      if(!['ArrowUp','ArrowDown','Home','End'].includes(e.key))return
      e.preventDefault()
      const options=[...menu.querySelectorAll('button:not(:disabled)')]
      const next=options.indexOf(document.activeElement)+(e.key==='ArrowUp'?-1:1)
      const i=e.key==='Home'?0:e.key==='End'?options.length-1:(next+options.length)%options.length
      options[i]?.focus()
    }
  }

  // Triggering a different profile from Settings must go through its draft guard.
  actions.addEventListener('click',event=>{
    const target=event.target.closest('button')
    if(!target||settingsPage.hidden)return
    event.stopImmediatePropagation()
    actions.hidePopover()
    guarded(()=>target.onclick())
  },true)

  function profileMenu(p,event,trigger){
    const i=profiles.indexOf(p)
    if(i<0)return
    const more=document.getElementById('fleet').rows[i]?.querySelector('.more')
    if(!more)return
    more.click()
    position(actions,event,trigger)
  }
  function clipboard(label,text){
    item(label,'copy',async()=>{
      const feedback=document.getElementById('feedback')
      try{
        await navigator.clipboard.writeText(text)
        feedback.textContent='Copied to clipboard'
      }catch{
        feedback.textContent='Clipboard unavailable. Select text and press Ctrl+C.'
        log('ERROR','Clipboard access was unavailable.')
      }
    })
  }
  function logMenu(target){
    const entry=target.closest('.entry')
    const tab=target.closest('#channels button')
    const key=tab?.textContent||channel
    const chosen=getSelection()
    if(!chosen.isCollapsed && feed.contains(chosen.anchorNode) && feed.contains(chosen.focusNode))
      clipboard('Copy selection',chosen.toString())
    if(entry)clipboard('Copy line',[...entry.children].map(n=>n.textContent).join(' '))
    const source=entry?logs.find(l=>l.row===entry)?.source:key
    if(source && (source!==channel||document.body.classList.contains('collapsed')))
      item('Show '+source,'terminal',()=>{expand();showLogs(source)})
    const p=destinations.get(source)?.p
    if(p){
      item('Open desktop',p.id,()=>guarded(()=>switchDesktop(p)))
      item('Log Explorer','search',()=>guarded(()=>{switchDesktop(p);bringTool('Log Explorer')}))
    }else if(source==='Discord')item('Open Discord','Discord',()=>discordNav.click())
    if(!tab||key===channel){
      item('Copy visible logs','copy',()=>{expand();document.getElementById('copy').click()})
      item('Jump to latest','down',()=>{expand();feed.scrollTop=0})
      item('Clear current view','trash',()=>document.getElementById('clear').click())
    }
    item(document.getElementById('collapse').dataset.tip,'terminal',collapse)
    return 'Live logs · '+key
  }
  function appMenu(){
    item('Dashboard','Dashboard',()=>home.click())
    item('Add profile','plus',()=>guarded(()=>document.getElementById('addProfile').click()))
    item('Performance','Performance',()=>perfNav.click())
    item('Operations','Operations',()=>opsNav.click())
    item('Global Settings','settings',()=>settingsNav.click())
    item('Recovery & exit','refresh',()=>window.eccMaintenance())
    return 'Etherium Command Center'
  }
  function dashboardMenu(){
    for(const id of ['addProfile','startAll','stopAll']){
      const target=document.getElementById(id)
      item(id==='addProfile'?'Add profile':target.textContent,id==='addProfile'?'plus':id==='startAll'?'play':'stop',()=>target.click()).disabled=target.disabled
    }
    item('Operations','Operations',()=>opsNav.click())
    item('Performance','Performance',()=>perfNav.click())
    return 'Dashboard'
  }
  document.addEventListener('contextmenu',event=>{
    const target=event.target
    if(event.defaultPrevented||target.closest('input,textarea,select,[contenteditable],dialog,#desk'))return
    const origin=target.closest('#fleet tr,nav .game,#logs,#dashboard,body > header,body > footer')
    if(!origin)return
    event.preventDefault()
    const start=performance.now()
    if(panel.matches(':popover-open'))panel.hidePopover()
    if(actions.matches(':popover-open'))actions.hidePopover()
    const row=origin.closest('#fleet tr')
    if(row||origin.matches('nav .game')){
      const p=row?profiles[row.sectionRowIndex]:profiles.find(profile=>profile.nav===origin)
      if(!p)return
      profileMenu(p,event,row?.querySelector('.more')||origin)
      log('CONTEXT','Opened actions for the selected profile.')
    }else{
      const title=document.createElement('strong')
      panel.replaceChildren(title)
      title.textContent=origin.id==='logs'?logMenu(target):origin.id==='dashboard'?dashboardMenu():appMenu()
      panel.setAttribute('aria-label',title.textContent)
      panel.showPopover()
      position(panel,event,target.closest('button,[tabindex]')||origin)
      log('CONTEXT',origin.id==='logs'?'Opened Live Logs menu.':origin.id==='dashboard'?'Opened dashboard menu.':'Opened application menu.')
    }
    log('PERF','Prepared and positioned a context menu.',performance.now()-start)
  })
})()

;globalThis.eccScriptTrace?.('finish','context-menus.js');
