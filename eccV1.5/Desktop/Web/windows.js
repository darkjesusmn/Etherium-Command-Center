'use strict';
;globalThis.eccScriptTrace?.('start','windows.js');

// All coordinates are local to the active desktop. The log drawer and shell
// stay outside it even when a tool is maximized or several tools are tiled.
(() => {
  const desktop = document.getElementById('desk')
  const windows = () => [...desktop.querySelectorAll(':scope > .window')].filter(w => !w.hidden && w.offsetWidth)
  const state = new WeakMap()
  function change(action,apply) {
    const started=performance.now()
    const trace=(level,text,ms)=>window.eccDiagnostic?.(level,'Desktop windows',action+' · '+text,ms)
    trace('DEBUG','Applying a placement change.')
    try{
      apply()
      trace('CONTEXT','Updated the desktop window arrangement.')
    }catch(error){
      trace('CONTEXT','ECC could not confirm the requested window arrangement. Some windows may have moved.');trace('ERROR','Window placement failed. Review the current desktop arrangement before moving any window again.')
      throw error
    }finally{trace('PERF','Applied window placement.',performance.now()-started)}
  }
  let layer = 10, picker, preview
  const style = document.createElement('style')
  style.textContent = `
    #desk .window .winhead{flex-shrink:0;user-select:none}
    #desk .window.tiled{min-width:0;min-height:0}
    #desk .window.tiled .content{min-height:0;overflow:auto}
    /* Prepare a bounded pair of visible surfaces before the first pointer
       move. Keep older tools eligible during a drag, including touch. */
    #desk>.window:nth-last-child(-n+2 of .window:not([hidden])),
    #desk .window.is-dragging{will-change:transform}
    .tile-preview{position:absolute;inset:0;pointer-events:none;z-index:2147483645}
    .tile-preview div{position:absolute;background:#412e9255;border:1px solid #c294ff;border-radius:12px}
    .tile-preview div:first-child{background:#00eaff30;border:2px solid #1eeeff}
    .tile-picker{position:absolute;z-index:2147483646;top:6px;inset-inline:0;width:max-content;margin-inline:auto;
      background:#091329fa;color:#e4f9ff;display:flex;align-items:center;gap:6px;padding:6px 9px;
      border:1px solid var(--cyan);border-radius:12px;max-width:99%;overflow:auto}
    .tile-picker button{padding:5px;flex:none;font-size:.8rem}
    .tile-picker svg{width:44px;height:30px}
    .tile-picker strong{font-size:.83rem;white-space:nowrap}
    .tile-picker button[aria-pressed=true]{border-color:var(--cyan)}
  `
  document.head.append(style)
  const clamp = (x, max) => Math.max(0, Math.min(max, x))
  // Removing and restoring the animation rule replays the entrance on release.
  // Finish only an in-flight entrance, leaving child and later open animations alone.
  function finishEntrance(w){
    for(const effect of w.getAnimations())if(effect.animationName==='appear')effect.finish()
  }
  const measureFit = (w,width,height) => {
    if (w.hidden || w.classList.contains('is-dragging')) return
    const panelWidth=w.offsetWidth
    if (!panelWidth) return
    const {offsetLeft,offsetTop}=w
    const x = clamp(offsetLeft, width - panelWidth)
    const y = clamp(offsetTop, height - w.offsetHeight)
    const left=offsetLeft!==x,top=offsetTop!==y
    if(left||top)return ()=>{
      if(left)w.style.left=x+'px'
      if(top)w.style.top=y+'px'
    }
  }
  // Read all window bounds before writing any positions.
  const fit=w=>measureFit(w,desktop.clientWidth,desktop.clientHeight)?.()
  // Desktop and responsive panels often resize together. Fit each panel once.
  const bounds=new ResizeObserver(entries=>{
    const panels=entries.some(e=>e.target===desktop)
      ? [...desktop.querySelectorAll(':scope > .window')]
      : entries.map(e=>e.target)
    if(!panels.length || panels.every(w=>w.classList.contains('is-dragging')))return
    const width=desktop.clientWidth,height=desktop.clientHeight
    panels.map(w=>measureFit(w,width,height)).forEach(move=>move?.())
  })
  bounds.observe(desktop)
  const full = [0,0,1,1]
  function place(el, [x,y,w,h], gap=3) {
    Object.assign(el.style, {
      left:'calc('+x*100+'% + '+gap+'px)', top:'calc('+y*100+'% + '+gap+'px)',
      width:'calc('+w*100+'% - '+gap*2+'px)', height:'calc('+h*100+'% - '+gap*2+'px)',
      right:'auto', bottom:'auto'
    })
  }
  function geometry(w) {
    return Object.fromEntries(['top','left','bottom','right','width','height','resize'].map(k=>[k,w.style[k]]))
  }
  function arrange(w, rect) {
    const s = state.get(w)
    if (!s.snap) s.original = geometry(w)
    s.snap = rect
    w.classList.add('tiled')
    w.classList.toggle('maximized',rect===full)
    place(w,rect,rect === full ? 0 : 3)
  }
  function restore(w) {
    const s = state.get(w)
    if (!s.snap) return
    Object.assign(w.style,s.original)
    w.classList.remove('tiled','maximized')
    s.snap = null
    fit(w)
  }
  // Fill a rectangular area with equal rows, extending the final row if odd.
  function grid(n, columns, x=0, y=0, width=1, height=1) {
    const rows = Math.ceil(n/columns)
    return Array.from({length:n},(_,i)=>{
      const row = Math.floor(i/columns), count = Math.min(columns,n-row*columns)
      return [x+width*(i%columns)/count,y+height*row/rows,width/count,height/rows]
    })
  }
  function options(n, edge) {
    const right=edge.includes('r'), bottom=edge.includes('b')
    const corner=edge.length===2
    const turn = list => list.map(([x,y,w,h])=>[right?1-x-w:x,bottom?1-y-h:y,w,h])
    const choices=[]
    if (n>1) {
      const focus=turn([[0,0,.5,1],...grid(n-1,n>4?2:1,.5,0,.5,1)])
      const mosaic=turn(grid(n,n>4?3:2))
      choices.push(['Focus',focus],['Grid',mosaic])
      if (n===3 && corner) choices.unshift(['Corner',turn([[0,0,.5,.5],[0,.5,.5,.5],[.5,0,.5,1]])])
      else if (n>3) choices.reverse()
      if (n===3 && desktop.clientWidth>880) choices.push(['Columns',turn(grid(3,3))])
      if (n===2) choices[1]=['Rows',turn(grid(2,1))]
    }
    const vertical=edge==='t'||edge==='b'
    const single = vertical ? [0,0,1,.5] : [0,0,.5,corner ? .5 : 1]
    choices.push(['Just this app',turn([single])])
    if (edge==='t') choices.push(['Maximize',[full]])
    if (vertical && n===2) choices.unshift(choices.splice(1,1)[0])
    return choices
  }
  function clearPreview() { preview?.remove(); preview=null }
  function hint(rects) {
    // Crossing between edges can reuse the same compositor surfaces.
    if(!preview){
      preview=document.createElement('div')
      preview.className='tile-preview'
    }
    while(preview.childElementCount>rects.length)preview.lastElementChild.remove()
    rects.forEach((rect,i)=>{
      const pane=preview.children[i]||preview.appendChild(document.createElement('div'))
      place(pane,rect)
    })
    if(!preview.isConnected)desktop.append(preview)
  }
  function dismiss() { picker?.remove(); picker=null; clearPreview() }
  document.addEventListener('pointerdown',e=>{
    if(picker && !picker.contains(e.target)) dismiss()
  },true)
  document.addEventListener('keydown',e=>{
    if (picker && e.key==='Escape') { e.preventDefault(); e.stopImmediatePropagation(); dismiss() }
  },true)
  function choose(group,choices,applyDefault) {
    dismiss()
    const before=group.map(w=>({style:geometry(w),...state.get(w)}))
    const apply = rects => change('Tile windows',()=>{
      group.forEach((w,i)=>{
        if (!w.isConnected) return
        if (rects[i]) arrange(w,rects[i])
        else {
          Object.assign(w.style,before[i].style)
          state.set(w,{snap:before[i].snap,original:before[i].original})
          w.classList.toggle('tiled',!!before[i].snap)
          w.classList.toggle('maximized',before[i].snap===full)
          fit(w)
        }
      })
      window.eccWindowLayout.commit(group)
    })
    if (applyDefault) apply(choices[0][1])
    if (choices.length===1) return
    picker=document.createElement('div')
    picker.className='tile-picker'
    picker.innerHTML='<strong>Arrange windows</strong>'
    choices.forEach(([name,rects],index)=>{
      const option=document.createElement('button')
      option.dataset.tip=name
      option.setAttribute('aria-label',name)
      option.setAttribute('aria-pressed',String(applyDefault && index===0))
      option.innerHTML='<svg viewBox="0 0 100 64" aria-hidden="true">'+rects.map(([x,y,w,h],i)=>
        '<rect rx="4" x="'+(x*100+2)+'" y="'+(y*64+2)+'" width="'+(w*100-4)+'" height="'+(h*64-4)+'" fill="'+(i?'#ab83ec':'#16e4ff')+'"/>'
      ).join('')+'</svg>'
      option.onpointerenter=()=>hint(rects)
      option.onpointerleave=clearPreview
      option.onclick=()=>{apply(rects);dismiss()}
      picker.append(option)
    })
    const done=document.createElement('button')
    done.textContent='Done'
    done.onclick=dismiss
    picker.append(done)
    desktop.append(picker)
  }
  function groupFor(w) {
    return [w,...windows().filter(v=>v!==w).sort((a,b)=>Number(b.style.zIndex)-Number(a.style.zIndex))]
  }
  function snapWindow(w,edge) {
    if (!state.has(w) || w.hidden) return
    const group=groupFor(w)
    choose(group,options(group.length,edge),true)
  }
  function bindResize(w,head) {
    const handles=document.createDocumentFragment()
    for(const edge of ['n','s','e','w','ne','nw','se','sw']){
      const handle=document.createElement('span')
      handle.className='resize-edge'
      handle.dataset.edge=edge
      handle.style.cursor=edge+'-resize'
      handle.setAttribute('aria-hidden','true')
      handles.append(handle)
      handle.onpointerdown=e=>{
        const s=state.get(w)
        if(!e.isPrimary||e.button!==0||!s||s.snap===full||w.classList.contains('is-dragging'))return
        e.preventDefault()
        finishEntrance(w)
        const x=w.offsetLeft,y=w.offsetTop,width=w.offsetWidth,height=w.offsetHeight
        const right=x+width,bottom=y+height,areaW=desktop.clientWidth,areaH=desktop.clientHeight
        // A narrow tile must not jump to the normal minimum on first drag.
        const minW=Math.min(width,305),minH=Math.min(height,200)
        let dx=0,dy=0,frame=0,active=false
        let lastLeft,lastTop,lastWidth,lastHeight
        function draw(){
          frame=0
          const left=edge.includes('w')?clamp(x+dx,right-minW):x
          const top=edge.includes('n')?clamp(y+dy,bottom-minH):y
          const r=edge.includes('e')?Math.min(areaW,Math.max(x+minW,right+dx)):right
          const b=edge.includes('s')?Math.min(areaH,Math.max(y+minH,bottom+dy)):bottom
          // First draw converts percentage tiles to pixels. Later frames only
          // mutate changed axes, including when the pointer hits a limit.
          if(lastLeft===undefined){
            w.style.right='auto'
            w.style.bottom='auto'
          }
          if(left!==lastLeft)w.style.left=left+'px'
          if(top!==lastTop)w.style.top=top+'px'
          if(r-left!==lastWidth)w.style.width=r-left+'px'
          if(b-top!==lastHeight)w.style.height=b-top+'px'
          lastLeft=left; lastTop=top; lastWidth=r-left; lastHeight=b-top
        }
        handle.setPointerCapture(e.pointerId)
        handle.onpointermove=ev=>{
          if(ev.pointerId!==e.pointerId)return
          dx=ev.clientX-e.clientX
          dy=ev.clientY-e.clientY
          if(!active){
            if(!dx&&!dy)return
            active=true
            w.classList.add('is-dragging')
            if(s.snap&&width>=305&&height>=200){
              s.snap=s.previous=null
              w.classList.remove('tiled')
            }
          }
          if(!frame)frame=requestAnimationFrame(draw)
        }
        handle.onlostpointercapture=ev=>{
          if(ev.pointerId!==e.pointerId)return
          handle.onpointermove=handle.onlostpointercapture=null
          cancelAnimationFrame(frame)
          if(!active)return
          if(frame)draw()
          w.classList.remove('is-dragging')
          if(state.has(w))change('Resize window',()=>{
            fit(w)
            window.eccWindowLayout.commit([w])
          })
        }
      }
    }
    head.after(handles)
  }
  function manageWindow(w,head) {
    if (state.has(w)) return
    state.set(w,{snap:null})
    const raise=()=>{ w.style.zIndex=++layer }
    raise()
    w.addEventListener('pointerdown',raise)
    bounds.observe(w)
    const maximize=head.querySelector('button')
    for(const button of head.querySelectorAll('button[data-tip]')){
      if(!button.hasAttribute('aria-label'))button.setAttribute('aria-label',button.dataset.tip+' '+w.dataset.name)
    }
    const minimize=document.createElement('button')
    minimize.type='button'
    minimize.dataset.tip='Minimize'
    minimize.setAttribute('aria-label','Minimize '+w.dataset.name)
    minimize.textContent='−'
    maximize.before(minimize)
    minimize.onclick=()=>change('Minimize window',()=>{
      w.hidden=true
      updateToolShortcut(w,'minimized')
      shortcuts[w.dataset.name]?.focus({preventScroll:true})
    })
    w.restoreMinimized=()=>change('Restore minimized window',()=>{
      w.hidden=false
      updateToolShortcut(w,'open')
      raise()
      fit(w)
      minimize.focus({preventScroll:true})
    })
    maximize.onclick=()=>change(state.get(w).snap===full?'Restore window':'Maximize window',()=>{
      raise()
      const s=state.get(w)
      if(s.snap===full) {
        restore(w)
        if(s.previous) arrange(w,s.previous)
        s.previous=null
      } else {
        s.previous=s.snap
        arrange(w,full)
      }
      window.eccWindowLayout.commit([w])
    })
    head.ondblclick=e=>{if(!e.target.closest('button')) maximize.click()}
    head.oncontextmenu=e=>{
      e.preventDefault()
      const group=groupFor(w)
      choose(group,options(group.length,'t'),false)
    }
    head.onpointerdown=e=>{
      if(e.target.closest('button') || e.button!==0 || !e.isPrimary) return
      finishEntrance(w)
      const area=desktop.getBoundingClientRect()
      const ratio=(e.clientX-area.left-w.offsetLeft)/w.offsetWidth
      const grabY=e.clientY-area.top-w.offsetTop
      let active=false,frame=0,edge='',shownEdge='',x,y,ox,oy,width,height
      let drawnX,drawnY,groupSize
      function draw(){
        frame=0
        if(shownEdge!==edge){
          shownEdge=edge
          // Free movement needs neither sibling measurements nor stacking order.
          if(edge){
            groupSize??=windows().length
            hint(options(groupSize,edge)[0][1])
          }else clearPreview()
        }
        if(x===drawnX&&y===drawnY)return
        w.style.transform='translate3d('+(x-ox)+'px,'+(y-oy)+'px,0)'
        drawnX=x; drawnY=y
      }
      head.setPointerCapture(e.pointerId)
      head.onpointermove=ev=>{
        if (ev.pointerId!==e.pointerId) return
        if (!active) {
          if (Math.hypot(ev.clientX-e.clientX,ev.clientY-e.clientY)<4) return
          active=true
          restore(w)
          ox=w.offsetLeft; oy=w.offsetTop; width=w.offsetWidth; height=w.offsetHeight
          w.classList.add('is-dragging')
        }
        const px=ev.clientX-area.left, py=ev.clientY-area.top
        x=clamp(px-width*ratio,area.width-width)
        y=clamp(py-grabY,area.height-height)
        const side=px<24?'l':px>area.width-24?'r':''
        const vertical=py<24?'t':py>area.height-24?'b':''
        edge=side+vertical
        if(!frame&&(x!==drawnX||y!==drawnY||shownEdge!==edge))frame=requestAnimationFrame(draw)
      }
      head.onlostpointercapture=()=>{
        cancelAnimationFrame(frame)
        head.onpointermove=head.onlostpointercapture=null
        if (!active) return
        w.classList.remove('is-dragging')
        Object.assign(w.style,{transform:'',left:x+'px',top:y+'px',right:'auto',bottom:'auto'})
        clearPreview()
        if (edge) snapWindow(w,edge)
        else change('Move window',()=>window.eccWindowLayout.commit([w]))
      }
    }
    bindResize(w,head)
    window.eccWindowLayout.bind(w,{state,arrange,restore,fit,full,dismiss})
  }
  window.manageWindow=manageWindow
  window.releaseDesktopWindow=w=>{bounds.unobserve(w);state.delete(w)}
  window.snapWindow=snapWindow
  window.restoreDesktopWindow=restore
  window.fit=fit
})()

;globalThis.eccScriptTrace?.('finish','windows.js');
