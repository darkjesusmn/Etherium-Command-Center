'use strict';
;globalThis.eccScriptTrace?.('start','window-layout.js');

// Store only numeric local geometry. Never replay CSS strings from profile data.
(() => {
  const desktop = document.getElementById('desk')
  const tracked = new WeakMap()
  const resized = new Set()
  let timer
  const axes = ['left','top','width','height']
  const pixels = style => axes.map(k => style[k].endsWith('px') ? parseFloat(style[k]) : null)
  function applyPixels(w,values) {
    if (!Array.isArray(values)) return
    axes.forEach((k,i) => {
      const v=values[i]
      if (Number.isFinite(v) && v >= (i<2?0:1) && v <= 65536) w.style[k]=v+'px'
    })
  }
  function validTile(rect) {
    return Array.isArray(rect) && rect.length===4 &&
      rect.every(n=>Number.isFinite(n) && n>=0 && n<=1) &&
      rect[2]>0 && rect[3]>0 && rect[0]+rect[2]<=1.00001 && rect[1]+rect[3]<=1.00001
  }
  function baseline(w) {
    const entry=tracked.get(w)
    entry.width=w.style.width
    entry.height=w.style.height
    resized.delete(w)
  }
  function commit(group) {
    const start=performance.now()
    const log=(level,message,ms)=>window.eccDiagnostic?.(level,'Window layout',message,ms)
    log('DEBUG','Checking completed window changes.')
    try{
      if(capture(group)){
        window.eccLayout.save()
        log('CONTEXT','Queued changed window positions and sizes for storage.')
      }
    }catch(error){
      log('CONTEXT','ECC could not confirm the new window layout. Positions may change when this profile reopens.');log('ERROR','Could not capture the current window positions. Reopen the profile and verify its layout before adjusting it again.')
      throw error
    }finally{log('PERF','Window layout capture.',performance.now()-start)}
  }
  function capture(group) {
    let changed=false
    for (const w of group) {
      const entry=tracked.get(w)
      if (!entry || w.parentElement!==desktop || w.classList.contains('is-dragging')) continue
      baseline(w)
      const s=entry.manager.state.get(w)
      const layout=window.eccLayout.get()
      if (!layout) continue
      const next={bounds:pixels(w.style)}
      if (s.snap) {
        next.tile=s.snap
        next.normal=pixels(s.original)
        if (s.snap===entry.manager.full && s.previous) next.previous=s.previous
      }
      if (!layout.windows || typeof layout.windows!=='object' || Array.isArray(layout.windows)) layout.windows={}
      layout.windows[w.dataset.name]=next
      changed=true
    }
    return changed
  }
  function flush() {
    clearTimeout(timer)
    if (!resized.size) return
    commit([...resized])
    resized.clear()
  }
  // Native CSS resize has no reliable drag-end event. Ignore animation frames,
  // z-order, and viewport changes. Batch only changed inline dimensions.
  const observer=new MutationObserver(records=>{
    for (const {target:w} of records) {
      if (w.parentElement!==desktop || w.classList.contains('is-dragging')) continue
      const entry=tracked.get(w)
      if (entry.width===w.style.width && entry.height===w.style.height) continue
      resized.add(w)
      clearTimeout(timer)
      timer=setTimeout(flush,180)
    }
  })
  document.addEventListener('pointerup',flush,true)
  document.addEventListener('pointerdown',flush,true)
  window.addEventListener('pagehide',flush)

  function bind(w,manager) {
    const defaults=Object.fromEntries([...axes,'bottom','right','resize'].map(k=>[k,w.style[k]]))
    tracked.set(w,{manager,defaults})
    const saved=window.eccLayout.get()?.windows?.[w.dataset.name]
    if (saved) {
      if (validTile(saved.tile)) {
        applyPixels(w,saved.normal)
        const full=saved.tile.every((n,i)=>n===manager.full[i])
        manager.arrange(w,full?manager.full:saved.tile)
        if (full && validTile(saved.previous)) manager.state.get(w).previous=saved.previous
      }
      applyPixels(w,saved.bounds)
      manager.fit(w)
      window.eccDiagnostic?.('DEBUG','Desktop','Restored window geometry for the selected profile.')
    }
    baseline(w)
    observer.observe(w,{attributes:true,attributeFilter:['style']})
  }
  function reset(windows=desktop.querySelectorAll(':scope > .window,:scope > #control')) {
    for (const w of windows) {
      const entry=tracked.get(w)
      if (!entry) continue
      const {manager,defaults}=entry
      if (w.parentElement===desktop) manager.dismiss()
      manager.restore(w)
      manager.state.get(w).previous=null
      Object.assign(w.style,defaults)
      manager.fit(w)
      baseline(w)
    }
    window.eccDiagnostic?.('CONTEXT','Desktop','Restored default window placement for this profile.')
  }
  window.eccWindowLayout={bind,commit,reset}
})()

;globalThis.eccScriptTrace?.('finish','window-layout.js');
