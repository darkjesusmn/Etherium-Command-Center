;globalThis.eccScriptTrace?.('start','customize.js');
// Shortcuts are part of the current profile. Leave the buttons and their app
// handlers in place even when hidden so launchers and keyboard actions work.
(() => {
  'use strict'
  const rack=document.getElementById('shortcuts'), desktop=document.getElementById('desk')
  const sizes={small:40, medium:56, large:74}
  let drag, popup, blocked, geometry
  const log=(level,detail,ms)=>window.eccDiagnostic?.(level,'Desktop',detail,ms)
  function preferences(){
    const raw=window.eccLayout.get().icons||{}
    return {
      size:Object.hasOwn(sizes,raw.size)?raw.size:'medium',
      snap:raw.snap!==false,
      hidden:Array.isArray(raw.hidden)?raw.hidden:[],
      positions:raw.positions||{}
    }
  }
  function commit(settings,reason){
    const started=performance.now()
    log('DEBUG','Applying a shortcut layout change.')
    try{
      window.eccLayout.get().icons=settings
      window.eccLayout.save()
      arrange()
      log('CONTEXT',reason)
    }catch(error){
      log('CONTEXT','ECC could not finish updating the desktop shortcuts. Their saved positions may differ from the display.');log('ERROR','Could not apply the shortcut layout. Check desktop personalization and compare shortcut positions before retrying.')
      throw error
    }finally{log('PERF','Applied shortcut layout locally.',performance.now()-started)}
  }
  const clamp=(v,max)=>Math.min(max,Math.max(0,v))
  function target(x,y,snap){
    const {width,height,dx,dy}=geometry
    return {
      x:clamp(snap?Math.round(x/dx)*dx:Math.round(x),width-dx),
      y:clamp(snap?Math.round(y/dy)*dy:Math.round(y),height-dy)
    }
  }
  function arrange(resizing=false){
    if(desktop.hidden||!desktop.clientHeight||drag)return
    const start=performance.now()
    const prefs=preferences()
    const buttons=Array.from(rack.children)
    const visible=buttons.filter(b=>!prefs.hidden.includes(b.dataset.shortcut))
    const width=Math.max(1,desktop.clientWidth-16), available=Math.max(1,desktop.clientHeight-16)
    // Reserve the default control window only for automatic packing. Dragging
    // still uses the desktop width and never writes a temporary reflow to disk.
    const compact=width>=760&&(width<1320||available<420)&&available>=184
    const height=compact?available-32:available
    const pack=compact?width-Math.max(308,innerWidth*.25)-16:width
    // Keep the default three columns clear of the game title and Server Control.
    // Shrink the tiles on exceptionally small desktops rather than losing rows.
    let size=sizes[prefs.size]
    let dx,dy,cols,rows
    do {
      dx=Math.min(width,Math.max(compact?74:86,size+44))
      dy=Math.min(height,size+48)
      cols=Math.floor(pack/dx)
      rows=Math.floor(height/dy)
      if(cols*rows>=visible.length||size<=28)break
      size-=4
    }while(true)
    const across=Math.min(cols,Math.max(3,Math.ceil(visible.length/rows)))
    // The default grid stays in place between breakpoints. Drag limits still
    // follow every pixel, including when the shortcut styles need no update.
    const previous=geometry
    const regular=!Object.keys(prefs.positions).length&&across*rows>=visible.length
    geometry={width,height,dx,dy,size,across,regular,compact,icons:window.eccLayout.get().icons}
    if(resizing===true&&regular&&previous?.regular&&previous.compact===compact&&previous.icons===geometry.icons&&previous.dx===dx&&
       previous.dy===dy&&previous.size===size&&previous.across===across)return
    desktop.classList.toggle('compact-grid',compact)
    rack.classList.toggle('tight-labels',dx<86)
    rack.style.width=across*dx+'px'
    rack.style.setProperty('--tile-size',size+'px')
    rack.style.setProperty('--tile-width',dx+'px')
    rack.style.setProperty('--tile-height',dy+'px')
    let cells
    // A custom placement wins over an unplaced icon. A smaller viewport may
    // temporarily reflow neighbors but must never overwrite saved coordinates.
    const position=b=>prefs.positions[b.dataset.shortcut]
    const priority=Object.keys(prefs.positions)
    const rank=b=>position(b)?priority.indexOf(b.dataset.shortcut):priority.length
    const placed=[]
    for(const b of buttons)b.hidden=!visible.includes(b)
    for(const b of [...visible].sort((a,b)=>rank(a)-rank(b))){
      const saved=position(b), index=visible.indexOf(b)
      let p=saved&&Number.isFinite(saved.x)&&Number.isFinite(saved.y)
        ?target(saved.x,saved.y,prefs.snap):target(index%across*dx,Math.floor(index/across)*dy,true)
      const clear=c=>placed.every(t=>Math.abs(c.x-t.x)>=dx||Math.abs(c.y-t.y)>=dy)
      if(!clear(p)){
        if(!cells){
          cells=[]
          for(let col=0;col<cols;col++)for(let row=0;row<rows;row++)
            cells.push({x:col*dx,y:row*dy})
        }
        let nearest, distance=Infinity
        for(const cell of cells){
          const d=(cell.x-p.x)**2+(cell.y-p.y)**2
          if(d<distance&&clear(cell)){distance=d;nearest=cell}
        }
        if(nearest)p=nearest
      }
      placed.push(p)
      b.style.left=p.x+'px'
      b.style.top=p.y+'px'
    }
    log('PERF','Positioned desktop shortcuts',performance.now()-start)
  }
  function place(button,x,y){
    const prefs=preferences()
    const name=button.dataset.shortcut
    const dest=target(x,y,prefs.snap)
    // Prioritize this drop. If occupied, swap with the old location.
    const positions={[name]:dest}
    for(const other of rack.children){
      if(other===button||other.hidden)continue
      const {dx,dy}=geometry
      if(Math.abs(other.offsetLeft-dest.x)<dx/2&&Math.abs(other.offsetTop-dest.y)<dy/2)
        positions[other.dataset.shortcut]={x:button.offsetLeft,y:button.offsetTop}
    }
    for(const key of Object.keys(positions))delete prefs.positions[key]
    prefs.positions={...positions,...prefs.positions}
    commit(prefs,'Moved a desktop shortcut')
  }
  function finish(cancel=false){
    if(!drag)return
    const d=drag
    drag=null
    cancelAnimationFrame(d.frame)
    if(d.button.hasPointerCapture(d.id))d.button.releasePointerCapture(d.id)
    d.button.classList.remove('moving')
    d.button.style.removeProperty('translate')
    if(d.moved){
      blocked=d.button
      setTimeout(()=>{if(blocked===d.button)blocked=null},0)
      if(!cancel)place(d.button,d.x,d.y)
      else arrange()
    }
  }
  rack.addEventListener('click',e=>{
    if(blocked?.contains(e.target)){e.preventDefault();e.stopImmediatePropagation()}
  },true)
  rack.addEventListener('pointerdown',e=>{
    const button=e.target.closest('button')
    if(!button||drag||!e.isPrimary||e.button!==0||!geometry)return
    blocked=null
    button.setPointerCapture(e.pointerId)
    drag={button,id:e.pointerId,startX:e.clientX,startY:e.clientY,left:button.offsetLeft,top:button.offsetTop}
  })
  function track(e){
    const d=drag
    if(!d||e.pointerId!==d.id)return
    const x=e.clientX-d.startX,y=e.clientY-d.startY
    if(!d.moved&&x*x+y*y<25)return
    if(!d.moved){d.moved=true;d.button.classList.add('moving')}
    const p=target(d.left+x,d.top+y,false)
    d.x=p.x;d.y=p.y
    if(!d.frame)d.frame=requestAnimationFrame(()=>{
      d.frame=0
      d.button.style.translate=(d.x-d.left)+'px '+(d.y-d.top)+'px'
    })
  }
  rack.addEventListener('pointermove',track)
  rack.addEventListener('pointerup',e=>{if(e.pointerId===drag?.id){track(e);finish()}})
  for(const type of ['pointercancel','lostpointercapture'])
    rack.addEventListener(type,e=>{if(e.pointerId===drag?.id)finish(true)})
  rack.addEventListener('keydown',e=>{
    if(e.key==='Escape'&&drag){e.preventDefault();finish(true);return}
    if(!e.altKey||!geometry)return
    const step={ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowUp:[0,-1],ArrowDown:[0,1]}[e.key]
    if(!step)return
    e.preventDefault()
    const b=e.target.closest('button')
    place(b,b.offsetLeft+step[0]*geometry.dx,b.offsetTop+step[1]*geometry.dy)
  })

  function menu(x,y){
    if(desktop.hidden)return
    popup?.remove()
    const box=popup=document.createElement('section')
    box.className='spawnMenu shortcutMenu'
    box.popover='auto'
    box.setAttribute('aria-label','Customize desktop')
    box.innerHTML='<h3>Desktop</h3><label>Icon size<select><option value="small">Small</option><option value="medium">Medium</option><option value="large">Large</option></select></label>'+
      '<label><input type="checkbox">Snap to grid</label><button>Auto arrange icons</button>'+
      '<details><summary>Show shortcuts</summary></details><button>Reset desktop layout</button>'
    const prefs=preferences()
    const size=box.querySelector('select'),snap=box.querySelector('input')
    size.value=prefs.size
    size.onchange=()=>{prefs.size=size.value;commit(prefs,'Changed desktop icon size')}
    snap.checked=prefs.snap
    snap.onchange=()=>{prefs.snap=snap.checked;commit(prefs,'Changed shortcut grid snapping')}
    const [arrangeButton,reset]=box.querySelectorAll('button')
    arrangeButton.onclick=()=>{
      prefs.positions={}
      commit(prefs,'Auto arranged desktop shortcuts')
      box.hidePopover()
    }
    const list=box.querySelector('details')
    for(const b of rack.children){
      const name=b.dataset.shortcut
      const row=document.createElement('label'),input=document.createElement('input')
      input.type='checkbox'
      input.checked=!prefs.hidden.includes(name)
      input.onchange=()=>{
        prefs.hidden=prefs.hidden.filter(k=>k!==name)
        if(!input.checked)prefs.hidden.push(name)
        commit(prefs,'Changed desktop shortcut visibility')
      }
      row.append(input,name)
      list.append(row)
    }
    reset.onclick=()=>{
      if(reset.textContent!=='Confirm reset'){
        reset.textContent='Confirm reset'
        const note=document.createElement('small')
        note.textContent='Restores icon and window layouts for this profile.'
        reset.before(note)
        fit()
        return
      }
      box.hidePopover()
      window.eccLayout.reset()
    }
    box.ontoggle=()=>{if(!box.matches(':popover-open'))box.remove()}
    function fit(){
      box.style.left=clamp(x,innerWidth-box.offsetWidth-8)+'px'
      box.style.top=clamp(y,innerHeight-box.offsetHeight-8)+'px'
    }
    list.ontoggle=fit
    document.body.append(box)
    box.showPopover()
    fit()
    log('DEBUG','Opened desktop customization')
  }
  desktop.addEventListener('contextmenu',e=>{
    if(e.defaultPrevented||e.target.closest('.window'))return
    e.preventDefault()
    menu(e.clientX,e.clientY)
  })
  function mount(returning=false,waitForLayout=false){
    finish(true)
    popup?.remove()
    // A previously laid-out rack is already wired. When it becomes visible
    // ResizeObserver supplies its new dimensions after the browser's layout.
    if(returning&&geometry&&geometry.icons===window.eccLayout.get().icons)return
    if(desktop.hidden)geometry=null
    rack.classList.add('customizable')
    for(const b of rack.children){
      b.dataset.shortcut=b.textContent.trim()
      if(!b.dataset.tip.includes('Alt + arrows'))b.dataset.tip+=' · Drag or use Alt + arrows to move'
    }
    if(waitForLayout){
      // New shortcuts need fresh placement even on equal-size profile
      // switches. Let the browser finish laying out the log composer first.
      geometry=null
      sizeObserver.unobserve(desktop)
      sizeObserver.observe(desktop)
    }else arrange()
  }
  const sizeObserver=new ResizeObserver(()=>{if(rack.classList.contains('customizable'))arrange(true)})
  sizeObserver.observe(desktop)
  // Context-menu actions can open a window in the same task as a switch.
  function ensureLayout(){if(!geometry)arrange()}
  window.eccCustomize={mount,menu,arrange,ensureLayout,sizes:Object.freeze(sizes)}
})()

;globalThis.eccScriptTrace?.('finish','customize.js');
