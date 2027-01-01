'use strict';
// Earliest deferred script. Only local package names and durations cross the bridge.
(()=>{
  const clock=()=>performance.now()
  const started=clock(),times=new Map(),pending=new Map()
  // Append only. These indexes are the numeric LAN protocol in LanConsole.cs.
  // Never derive diagnostic labels from an exception, URL text or a DOM caption.
  const assets='unknown image portrait wallpaper media font lan-session.js agent-tools.css agent-tools.js agents.css agents.js art.js context-menus.css context-menus.js customize.css customize.js dashboard.css dashboard.js desktop.css desktop.js detect.js diagnostics.js discord.css discord.js editors.css editors.js embed-editor.css embed-editor.js header.css header.js history.js icons.js images.js lan-users.css lan-users.js layout.js lifetime.css lifetime.js maintenance.js mod-plan.js mod-view.css mod-view.js operations.css operations.js overview-side.css overview-side.js patch-dialogs.css patch-dialogs.js performance.css performance.js personalize.css planning.css planning.js remote.css remote.js reply-library.css reply-library.js settings-runtime.js settings.css settings.js tools.css tools.js window-layout.js windows.js wizard.css wizard.js browser-preview.js settings-preview.js landscape.svg'.split(' ')
  const stages=['resource','load','initialize','execute','reject']
  const page='web-'+Math.floor(performance.timeOrigin)
  if(window.eccLan)window.eccReportServerFailure=(operation,accepted,request)=>
    window.eccLan.interfaceFailure(100*stages.indexOf('execute')+assets.indexOf('remote.js'),operation,
      accepted?'refreshFailed':'deliveryUnknown',request)
  let next=0
  const label=src=>{
    try{
      const url=new URL(src,location.href),file=url.pathname.split('/').pop()
      if(url.origin===location.origin&&url.pathname===new URL(file,location.href).pathname&&
         assets.includes(file)&&/\.(js|css|svg)$/.test(file))return file
    }catch{}
    return 'unknown'
  }
  const send=(level,area,description,durationMs=0)=>{
    try{
      if(window.eccLan?.diagnostic)window.eccLan.diagnostic(level,area,description,durationMs)
      else if(window.eccProfileStore)window.chrome.webview.postMessage({type:'desktop.diagnostic',level,area,description,durationMs})
      else console.debug('[ECC]',level,area,description,durationMs)
    }catch{}
  }
  // A capture listener observes dispatch only. Never infer that an async write
  // succeeded from a click or associate late errors with the last clicked button.
  const controls=new Set('start stop restart startAll stopAll addProfile serverAuth openJournal copy clear collapse send updateBadge confirm connect openEcc save cancel apply refresh'.split(' '))
  const views=['control','dashboard','logs','desk','login']
  let active=null,queued=0,skipped=0
  function dispatch(event){
    const node=event.target?.closest?.('button,select,form,[data-action]')
    if(!node)return
    if(queued>=12){skipped++;return}
    queued++
    const control=[node.id,node.dataset?.action].find(value=>controls.has(value))||event.type
    const view=views.find(name=>node.closest('#'+name))||(node.closest('dialog')?'dialog':'shell')
    const sequence=++next
    const request={event,start:clock(),control,sequence,id:page+'-'+sequence+' '+view+'/'+control,failed:false}
    active=request
    setTimeout(()=>{
      queued--
      if(active===request)active=null
      const elapsed=clock()-request.start
      send('DEBUG','Interface action',request.id+' parent='+page+' source='+(event.isTrusted?'input':'script')+' stage=dispatch attempt=1')
      send('CONTEXT','Interface action',request.id+(request.failed?' handler failed. Check Journal before repeating.':' dispatched. Check the operation response for its outcome.'))
      send('PERF','Interface action',request.id+' elapsed to next task including scheduling delay. Retries=0 skipped='+skipped,elapsed)
      skipped=0
    },0)
  }
  for(const type of ['click','change','submit'])addEventListener(type,dispatch,true)
  let reset=0,drops=0
  const reported=new Set(),failedScripts=new Set()
  function failure(stage,asset,event){
    const now=clock()
    if(asset.endsWith('.js'))failedScripts.add(asset)
    if(now>=reset){
      if(drops)send('PERF','Interface startup',page+' suppressed '+drops+' repeated or excess failure reports in the previous window.')
      reset=now+60000;reported.clear();drops=0
    }
    const action=stage==='execute'&&active?.event.eventPhase?active:null
    if(action)action.failed=true
    const code=100*stages.indexOf(stage)+assets.indexOf(asset)
    // Keep LAN within its four-slot report queue. Desktop can identify a
    // mixed burst of missing images, styles and scripts without flooding Program.
    const key=action?code+'-'+action.id:code
    const limit=window.eccLan?4:8
    if(reported.size>=limit||reported.has(key)){drops++;return}
    reported.add(key)
    const sequence=action?.sequence||++next
    const id=(action?.id||page+'-'+sequence)+' '+stage+' '+asset
    let family='unknown'
    // Only inspect built-in classes. Arbitrary rejection reasons may have getters.
    try{
      for(const type of [TypeError,ReferenceError,SyntaxError,RangeError,Error])
        if(event?.error instanceof type){family=type.name;break}
    }catch{}
    const pos=n=>Number.isInteger(n)&&n>0&&n<=1000000?n:0
    send('DEBUG','Interface startup',id+' parent='+page+' attempt=1 family='+family+' line='+pos(event?.lineno)+' column='+pos(event?.colno))
    send('CONTEXT','Interface startup',id+(stage==='resource'?' missing display resource. Check the installed artwork or stylesheet and reopen this view.':
      ' did not finish. Check Journal for the last host response before repeating a command.'))
    if(window.eccLan?.interfaceFailure)window.eccLan.interfaceFailure(code,action?.control||(['initialize','load'].includes(stage)?'startup':'unknown'),family==='unknown'?stage:family,sequence)
    else send('ERROR','Interface failure','Desktop '+stage+' '+asset)
    // We know the page age even when a failed script never ran its first line.
    // Keep this distinct from the script duration reported below.
    send('PERF','Interface startup',id+' elapsed since diagnostics startup. Reports dropped='+drops,now-started)
  }
  globalThis.eccScriptTrace=(stage,name)=>{
    if(!assets.includes(name)||!name.endsWith('.js'))return
    if(stage==='start'){pending.set(name,clock());return}
    if(stage!=='finish'||!pending.has(name))return
    times.set(name,clock()-pending.get(name));pending.delete(name)
  }
  addEventListener('error',event=>{
    const target=event.target
    if(target?.tagName==='IMG'){
      // Provider thumbnails have their own fallback and retry diagnostics.
      if(target.closest('.mv-thumb')||target.classList.contains('gt-thumbnail')||target.onerror)return
      const portrait=target===document.querySelector('header img')
      failure('resource',portrait?'portrait':target.closest('#wallpaper')?(label(target.src)==='landscape.svg'?'landscape.svg':'wallpaper'):'image')
      if(!portrait)target.hidden=true
      return
    }
    if(target?.tagName==='LINK')return failure('resource',label(target.href))
    if(target?.tagName==='SCRIPT')return failure('load',label(target.src))
    if(target!==window)return failure('resource',['VIDEO','AUDIO','SOURCE'].includes(target?.tagName)?'media':'unknown')
    const file=label(event.filename)
    const began=pending.get(file)
    failure(began===undefined?'execute':'initialize',file,event)
    if(began!==undefined){
      send('PERF',file,'Time before script initialization failed',clock()-began)
      pending.delete(file)
    }
  },true)
  // Reading rejection reasons or stacks can expose commands, credentials and paths.
  addEventListener('unhandledrejection',()=>failure('reject','unknown'))
  // Desktop may replace the startup illustration before DOMContentLoaded.
  const scene=document.querySelector('#wallpaper img[src="landscape.svg"]')
  if(scene){
    if(scene.complete&&!scene.naturalWidth)failure('resource','landscape.svg')
    else if(!scene.complete)scene.addEventListener('error',()=>{
      if(!scene.isConnected)failure('resource','landscape.svg')
    },{once:true})
  }
  document.fonts?.addEventListener?.('loadingerror',()=>failure('resource','font'))
  addEventListener('DOMContentLoaded',()=>{
    if(document.querySelector('script[src="lan-session.js"]')){
      const session=window.eccSessionStartup
      if(!session)failure('load','lan-session.js')
      else if(!Number.isFinite(session.elapsed))failure('initialize','lan-session.js')
      else times.set('lan-session.js',session.elapsed)
      delete window.eccSessionStartup
    }
    // Stylesheets can fail before this deferred script starts.
    for(const link of document.querySelectorAll('link[rel="stylesheet"]')){
      if(link.disabled||label(link.href)==='unknown')continue
      // Chromium can leave an empty CSSStyleSheet on a failed package fetch.
      // Local file policy can also forbid reading cssRules on a healthy sheet.
      let missing=!link.sheet
      try{missing ||= link.sheet.cssRules.length===0}catch{}
      if(missing)failure('resource',label(link.href))
    }
    for(const name of pending.keys())failure('initialize',name)
    // A failed fetch can race installation of the deferred error listener.
    for(const script of document.querySelectorAll('script[defer][src]')){
      const name=label(script.src)
      if(name!=='unknown'&&!times.has(name)&&!failedScripts.has(name))failure('load',name)
    }
    const batch=[]
    for(const [name,ms] of times)batch.push(name+' '+ms.toFixed(2))
    // Batch once per page. Avoid a native round trip per script or per frame.
    for(let i=0;i<batch.length;i+=10){
      const entries=batch.slice(i,i+10)
      const id=page+'-batch'+(1+i/10)+' ',files=entries.map(v=>v.split(' ')[0]).join(', ')
      send('DEBUG','Interface startup',id+'parent='+page+' stage=initialize attempt=1 '+files)
      send('CONTEXT','Interface startup',id+'Initialized '+files+'. Control responses are checked separately.')
      send('PERF','Interface startup',id+'Execution ms excluding file loading, retries=0. '+entries.join(', '),entries.reduce((sum,v)=>sum+Number(v.split(' ')[1]),0))
    }
    pending.clear();times.clear()
  },{once:true})
  times.set('diagnostics.js',clock()-started)
})();

// Static, shared guidance. Never inspect the current value or copy form data into help.
window.eccFieldHelp=(()=>{
  const entries=new Map(),nodes=new WeakMap()
  let sequence=0
  function describe(input,help,key){
    input.dataset.guide=key
    const ids=new Set((input.getAttribute('aria-describedby')||'').split(/\s+/).filter(Boolean))
    ids.add(help.id)
    input.setAttribute('aria-describedby',[...ids].join(' '))
  }
  function attach(input,key,options={}){
    const field=entries.get(key)
    if(!input||!field)return
    const host=options.host||input.closest('label')||input.parentElement
    if(!host)return
    const old=nodes.get(input)
    let help=old?.help
    const preset=input.type==='password'||options.preset==null||options.preset===''?field.default:options.preset
    const {note,disabled,correction}=options
    // Editing one value may refresh an entire group. Keep unchanged text
    // and accessible descriptions in place across keystrokes and repaints.
    if(old&&old.field===field&&old.preset===preset&&old.note===note&&old.disabled===disabled&&
       old.correction===correction&&help.parentElement===host&&!options.peers)return help
    if(!help){
      help=document.createElement('span')
      help.className='ecc-field-help'
      help.id='ecc-guide-'+(++sequence)
    }
    nodes.set(input,{help,field,preset,note,disabled,correction})
    // Keep the field name short when guidance lives inside its label.
    if(host.closest('label')?.contains(input)&&!input.hasAttribute('aria-label')&&!input.hasAttribute('aria-labelledby')){
      const label=host.closest('label').cloneNode(true)
      for(const extra of label.querySelectorAll('input,textarea,select,button,small,.ecc-field-help'))extra.remove()
      const name=label.textContent.trim()
      if(name)input.setAttribute('aria-label',name)
    }
    help.replaceChildren()
    const line=(name,text)=>{
      const item=document.createElement('span')
      item.className='efh-'+name
      item.textContent=text
      help.append(item)
      return item
    }
    line('purpose',field.purpose)
    line('rule',field.rule+' '+field.blank)
    const use=line('use','')
    const bold=text=>Object.assign(document.createElement('b'),{textContent:text})
    use.append(bold('Default'),' '+preset+' · ',bold('Example'),' '+field.example+' · '+field.effect)
    if(field.depends||note)line('note',[field.depends,note].filter(Boolean).join(' '))
    if(disabled)line('disabled',disabled)
    if(correction)line('correction',correction)
    if(help.parentElement!==host)host.append(help)
    describe(input,help,key)
    for(const peer of options.peers||[])describe(peer,help,key)
    return help
  }
  attach.register=(group,fields)=>{
    for(const [key,field] of Object.entries(fields))entries.set(key,Object.freeze({...field,group,key}))
  }
  attach.get=key=>entries.get(key)
  attach.inventory=()=>[...entries.values()]
  return attach
})();

// Inline operation feedback is shared by desktop and LAN. It observes work,
// never starts it. One clock serves all visible operations without host polls.
window.eccFeedback=(()=>{
  const views=new WeakMap(),running=new Set()
  const labels={pending:'Pending',progress:'In progress',waiting:'Waiting for input',complete:'Complete',
    partial:'Partial',interrupted:'Interrupted',stale:'Stale',failed:'Failed'}
  let timer
  function text(el,value){if(el.textContent!==value)el.textContent=value}
  function elapsed(v,now){
    const seconds=Math.floor(Math.max(0,now-v.started)/1000)
    if(seconds===v.seconds)return
    v.seconds=seconds
    text(v.time,String(Math.floor(seconds/60)).padStart(2,'0')+':'+String(seconds%60).padStart(2,'0'))
  }
  function tick(){
    const now=performance.now()
    for(const v of running){
      if(!v.box.isConnected)running.delete(v)
      else if(!document.hidden)elapsed(v,now)
    }
    if(!running.size){clearInterval(timer);timer=null}
  }
  function create(parent){
    const make=(host,tag,cls)=>{
      const el=document.createElement(tag)
      el.className=cls
      host.append(el)
      return el
    }
    const box=make(parent,'section','ecc-feedback')
    const line=make(box,'div','ef-line')
    const label=make(line,'strong','ef-state')
    label.setAttribute('role','status')
    label.setAttribute('aria-atomic','true')
    const title=make(line,'span','ef-title')
    const time=make(line,'time','ef-time')
    time.setAttribute('aria-label','Elapsed minutes and seconds')
    const progress=make(box,'progress','ef-progress')
    const reason=make(box,'div','ef-reason')
    const link=make(box,'button','ef-journal')
    link.type='button'
    link.textContent='Journal'
    const v={box,label,title,time,progress,reason,link}
    link.onclick=()=>{
      if(v.journal&&canRead())window.eccOpenRequestJournal(v.journal)
    }
    views.set(parent,v)
    return v
  }
  function canRead(){
    const lan=window.eccLan
    return typeof window.eccOpenRequestJournal==='function'&&(!lan||!lan.ending&&lan.state?.canJournal&&lan.state.role==='Owner'&&lan.readJournal)
  }
  return (parent,info)=>{
    if(!parent)return
    let v=views.get(parent)
    if(v&&(!info||v.box.parentNode!==parent)){
      running.delete(v)
      v.box.remove()
      views.delete(parent)
      v=null
    }
    if(!info||!Object.hasOwn(labels,info.state))return
    v??=create(parent)
    const {state,title,reason,started,done,total,unit}=info
    const active=state==='pending'||state==='progress'||state==='waiting'
    const now=performance.now()
    if(Number.isFinite(started))v.started=started
    else if(v.started===undefined||active&&!v.active)v.started=now
    if(active||v.active||v.active===undefined||v.lastStart!==v.started)elapsed(v,now)
    v.lastStart=v.started
    v.active=active
    if(active){
      running.add(v)
      timer??=setInterval(tick,1000)
    }else running.delete(v)
    if(v.box.dataset.state!==state)v.box.dataset.state=state
    text(v.label,labels[state])
    text(v.title,title||'')
    const measured=state==='progress'&&Number.isFinite(done)&&Number.isFinite(total)&&total>0&&done>=0&&done<=total
    v.progress.hidden=!measured
    if(measured){
      if(v.progress.max!==total)v.progress.max=total
      if(v.progress.value!==done||!v.progress.hasAttribute('value'))v.progress.value=done
      v.progress.setAttribute('aria-label',title||'Operation progress')
    }
    const amount=measured?(unit==='%'?Math.floor(done/total*100)+'%':done.toLocaleString()+' / '+total.toLocaleString()+(unit?' '+unit:'')):''
    text(v.reason,[amount,reason].filter(Boolean).join(' · '))
    v.reason.hidden=!v.reason.textContent
    v.journal=typeof info.journal==='string'?info.journal:''
    v.link.hidden=!(v.journal&&canRead())
    return v.box
  }
})()
