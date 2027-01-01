'use strict'
;globalThis.eccScriptTrace?.('start','mod-view.js')
;(()=>{
  const views=['Installed','Discover','Downloads','Updates']
  const icons=['mods','modCompass','modDownload','refresh']
  Object.assign(paths,{
    modCompass:'M2 12a10 10 0 1 0 20 0a10 10 0 1 0-20 0M16.5 7.5l-3 6-6 3 3-6z',
    modDownload:'M12 2v13M6 9l6 6 6-6M3 16v5h18v-5'
  })
  const diagnostics=(level,message,ms=0)=>window.eccDiagnostic?.(level,'Mod catalog',message,ms)
  function add(parent,tag,cls,text){
    const node=document.createElement(tag)
    if(cls)node.className=cls
    if(text!=null)node.textContent=text
    parent.append(node)
    return node
  }
  function icon(parent,key){
    // ico only receives names from the local icon registry. Never parse provider markup.
    const name=typeof key==='string'&&Object.hasOwn(paths,key)?key:'mods'
    parent.insertAdjacentHTML('afterbegin',ico(name))
  }
  function tabs(body,selected,onSelect,available=views){
    const bar=add(body,'div','mv-tabs')
    bar.setAttribute('role','group')
    bar.setAttribute('aria-label','Mod views')
    views.forEach((name,i)=>{
      if(!available.includes(name))return
      const button=add(bar,'button','',name)
      button.type='button'
      button.dataset.tab=name
      button.setAttribute('aria-pressed',String(name===selected))
      icon(button,icons[i])
      button.onclick=()=>{
        if(name===selected)return
        const focus=button===document.activeElement
        onSelect(name)
        if(focus&&!button.isConnected)body.querySelector('.mv-tabs [aria-pressed=true]')?.focus({preventScroll:true})
      }
    })
    return bar
  }
  const text=value=>value==null?'':String(value).trim()
  const refs=value=>Array.isArray(value)?value.map(item=>text(typeof item==='object'?item?.name||item?.key||item?.id:item)).filter(Boolean).join(', ')||'None listed':text(value)
  const format=new Intl.NumberFormat()
  const sizeFormat=new Intl.NumberFormat(undefined,{maximumFractionDigits:2})
  function fileSize(bytes){
    if(!Number.isFinite(bytes)||bytes<0)return ''
    const units=['B','KiB','MiB','GiB','TiB','PiB']
    let unit=0
    while(bytes>=1024&&unit<units.length-1){bytes/=1024;unit++}
    return sizeFormat.format(bytes)+' '+units[unit]
  }
  const downloads=value=>Number.isSafeInteger(value)&&value>=0?format.format(value):text(value)
  const backgrounds=new Map()
  function backdrop(id){
    if(id==='mc')return 'landscape.svg'
    if(!['hy','pz','spt'].includes(id)||typeof gameArt!=='function')return ''
    if(!backgrounds.has(id))backgrounds.set(id,'data:image/svg+xml;charset=utf-8,'+encodeURIComponent(gameArt(id)))
    return backgrounds.get(id)
  }
  const failedCovers=new Map()
  function thumbnail(parent,row){
    const holder=add(parent,'span','mv-thumb'),src=row.thumbnail
    holder.setAttribute('aria-hidden','true')
    const remote=typeof src==='string'&&src.length<=1024&&(
      /^https:\/\/files\.sp-mod\.com\/mods\/[A-Za-z0-9_-]{1,128}\.(?:png|jpe?g|webp)$/.test(src)||
      /^https:\/\/(?:media|mediafilez)\.forgecdn\.net\/avatars\/[A-Za-z0-9_./%-]+\.(?:png|jpe?g|webp)$/.test(src)&&
      !/(?:\.\.|%(?:2e|2f|5c|25))/i.test(src))
    if(remote&&failedCovers.get(src)>performance.now()){
      icon(holder,row.icon)
      holder.title='Cover unavailable'
      return
    }
    if(remote||typeof src==='string'&&src.length<=1048576&&/^data:image\/(?:png|jpeg|webp);base64,[A-Za-z0-9+/]+={0,2}$/.test(src)){
      const image=add(holder,'img')
      image.alt=''
      image.decoding='async'
      image.loading='lazy'
      image.referrerPolicy='no-referrer'
      image.onerror=()=>{
        if(remote){
          if(failedCovers.size>=256)failedCovers.delete(failedCovers.keys().next().value)
          failedCovers.set(src,performance.now()+60000)
          diagnostics('DEBUG','Provider artwork unavailable. Using the mod icon for one minute.')
        }
        image.remove();icon(holder,row.icon)
        holder.title='Cover unavailable'
        const warning=parent.closest('.mv-details')?.querySelector('.mv-cover-note')
        if(warning)warning.hidden=false
      }
      image.src=src
    }else icon(holder,row.icon)
  }
  function identity(parent,row){
    thumbnail(parent,row)
    const labels=add(parent,'div','mv-identity')
    add(labels,'strong','',text(row.name)||'Unnamed mod')
    add(labels,'small','',text(row.author)||'Author unavailable')
  }
  function dropdown(parent,label,items){
    const control=add(parent,'select')
    control.setAttribute('aria-label',label)
    for(const item of items)add(control,'option','',item)
    return control
  }
  let serial=0
  // A provider match describes the bytes. Ownership and permission to change
  // them are independent and remain with the original inventory record.
  function fileAdvice(game,row){
    if(game==='pz'){
      if(row.ambiguous)return ['Check duplicate mod IDs','Resolve conflicting local entries before editing the profile.']
      if(row.status==='Missing')return [row.subscribed?'Waiting for Workshop files':'Missing local files',
        'Check Steam retrieval and the exact mod ID before starting. A subscription does not prove installation.']
      return row.workshopId?['Workshop item linked','One Workshop item can supply several mod IDs. Disabling a mod keeps the subscription and shared files.']:
        ['Local mod','Check the author’s installation instructions and required mod IDs.']
    }
    if(game==='spt')return [row.receiptVerified?'Installation receipt verified':'Verify the project',
      (row.receiptVerified?'Receipt and entry points agree. ':'Check the Forge author and supported SPT version. ')+
      'Check server, BepInEx client and headless requirements separately.']
    if(!['mc','hy'].includes(game))return
    if(row.identityConflict)return ['Check conflicting IDs','The provider match differs from the recorded project or file. Review the original installation before making changes.']
    const title=row.exactFile?'Exact file match':row.origin==='ECC managed'?'Managed file verified':
      row.origin==='Modpack'?'Pack file':row.providerProjectId?'Check the linked project':'Verify the project'
    const requirement={Both:'Match the required mods on the server and player PCs.',Client:'Client only. Check the publisher’s instructions before using this on a server.',
      Server:'Server-side release. Review the requirements of its dependencies.'}[row.side]
    const help=[row.origin==='Modpack'?'Review updates with the whole pack.':'',
      !row.exactFile&&row.origin!=='ECC managed'?'A name or project link alone cannot verify a release.':'',
      requirement||'Check the author, game version, loader and player requirements.',
      row.status==='Disabled'?'Disabled files stay on disk.':'Enabled files still need a successful game start.']
    return [title,help.filter(Boolean).join(' ')]
  }
  function catalog(body,{rows=[],selected,onSelect,empty,provider,actions,title='Mods',search=true,gameId=body.dataset.game,more}){
    const start=performance.now(),prefix='mv-'+(++serial)+'-'
    const root=add(body,'section','mv-catalog')
    root.setAttribute('aria-label',title)
    const filters=add(root,'div','mv-filters')
    const viewportBox=add(root,'div','mv-viewport')
    const pane=add(viewportBox,'div','mv-pane'),left=add(pane,'div','mv-master')
    const summary=add(left,'div','mv-summary')
    add(summary,'strong','',title)
    const count=add(summary,'span')
    count.setAttribute('role','status')
    add(summary,'small','',provider)
    const list=add(left,'div','mv-list'),spacer=add(list,'div','mv-spacer')
    list.setAttribute('role','listbox')
    list.setAttribute('aria-label',title)
    list.tabIndex=0
    const message=add(left,'div','mv-empty')
    message.setAttribute('role','status')
    const detail=add(pane,'aside','mv-details')
    detail.setAttribute('aria-label','Mod details')
    const art=backdrop(gameId)
    // The SVG landscape can contain thousands of paths. Rasterize once per
    // open catalog, then let object-fit crop the same bitmap on every resize.
    let scene,prepared=false
    function prepareScene(){
      if(prepared||!scene?.isConnected)return
      const image=scene
      // desktop.js owns the wallpaper, even when another profile is visible.
      // Copy its pixels without moving the original canvas into this window.
      const wallpaper=gameId==='mc'&&typeof originalArt!=='undefined'&&
        originalArt instanceof HTMLCanvasElement&&originalArt.width>=1440&&originalArt.height>=640?originalArt:null
      if(!wallpaper&&!image.naturalWidth){
        if(!image.hasAttribute('src'))image.src=art
        return
      }
      prepared=true
      const began=performance.now();diagnostics('DEBUG','Preparing a cached banner for this mod catalog.')
      try{
        const canvas=document.createElement('canvas')
        canvas.className='mv-scene'
        canvas.setAttribute('aria-hidden','true')
        canvas.width=gameId==='mc'?1440:1400
        canvas.height=gameId==='mc'?640:600
        const ctx=canvas.getContext('2d',{willReadFrequently:true})
        if(!ctx)throw Error('Canvas unavailable')
        if(wallpaper)ctx.imageSmoothingQuality='high'
        ctx.drawImage(wallpaper||image,0,0,canvas.width,canvas.height)
        image.replaceWith(canvas)
        scene=canvas
        diagnostics('CONTEXT','Mod selections and window resizes now reuse the rendered banner.')
      }catch{
        if(!image.hasAttribute('src'))image.src=art
        diagnostics('CONTEXT','The mod catalog kept the original image. Mod selections were not changed.');diagnostics('ERROR','Could not cache the mod banner. Reopen the catalog to check the original image.')
      }finally{
        diagnostics('PERF','Rendered the mod banner.',performance.now()-began)
      }
    }
    function mountScene(banner){
      if(scene){banner.append(scene);prepareScene();return}
      const image=scene=add(banner,'img','mv-scene')
      image.alt=''
      image.decoding='async'
      image.onload=prepareScene
      image.onerror=()=>{if(image.isConnected)diagnostics('ERROR','The bundled mod banner could not load.')}
      diagnostics('DEBUG','Preparing the local game banner for the mod catalog.')
      prepareScene()
    }
    let visible=rows,index=-1,height=68,frame=0,lastFirst=-1,lastEnd=-1,loading=false
    let lastSize=0,lastSelection=-1
    const mounted=new Map()
    // Recycle detached rows only when the fallback icon matches. Never
    // rebind an image node that may still receive load or error events.
    const spare=[]
    function clearRows(){
      mounted.clear()
      spacer.replaceChildren()
      lastFirst=lastEnd=-1
    }
    function draw(force=false,viewport){
      if(!visible.length||list.hidden)return
      // Read geometry before writing the spacer or its rows. When resizing
      // shortens the scroll range, account for the browser's pending clamp.
      viewport ??= list.clientHeight
      // Keep the pixel-to-index mapping stable during a drag. Recomputing
      // the pitch each frame replaced the visible slice at deep scroll offsets.
      const h=lastSize?height:Math.round(Math.max(68,Math.min(86,viewport/5)))
      const extent=visible.length*h
      const offset=Math.min(list.scrollTop,Math.max(0,extent-viewport))
      const nearEnd=offset>0&&extent-offset-viewport<=h*1.5
      const first=Math.max(0,Math.floor(offset/h)-3)
      const end=Math.min(visible.length,Math.ceil((offset+viewport)/h)+3)
      const resized=height!==h,sizeChanged=lastSize!==visible.length
      // Keep the current slice until one row of overscan remains. Small
      // scroll and resize events can then return without DOM mutations.
      if(!force&&!resized&&!sizeChanged&&lastFirst>=0&&
        lastFirst<=Math.max(0,Math.floor(offset/h)-1)&&
        lastEnd>=Math.min(visible.length,Math.ceil((offset+viewport)/h)+1))return nearEnd
      if(resized||sizeChanged)spacer.style.height=extent+'px'
      height=h
      lastSize=visible.length
      lastFirst=first;lastEnd=end
      // Keep overlapping rows mounted. Recreating raster images on every
      // wheel step repeatedly decodes catalog thumbnails on a busy UI.
      for(const [i,node] of mounted){
        if(i>=first&&i<end)continue
        node.remove()
        mounted.delete(i)
        if(node.recycleKey!==undefined&&spare.length<16)spare.push(node)
      }
      let previous=null
      for(let i=first;i<end;i++){
        const row=visible[i]
        let option=mounted.get(i)
        const created=!option
        if(created){
          const key=row.thumbnail?undefined:(row.icon||'')
          const slot=key===undefined?-1:spare.findIndex(n=>n.recycleKey===key)
          option=slot<0?document.createElement('div'):spare.splice(slot,1)[0]
          option.recycleKey=key
          option.className='mv-row'
          option.id=prefix+i
          option.dataset.index=i
          option.dataset.id=row.id
          option.setAttribute('role','option')
          option.setAttribute('aria-posinset',i+1)
          if(slot<0){
            identity(option,row)
            add(option,'span','mv-meta')
            add(option,'span','mv-state')
          }
          const [,labels,meta,state]=option.children
          labels.firstChild.textContent=text(row.name)||'Unnamed mod'
          labels.lastChild.textContent=[fileSize(row.bytes),text(row.author)].filter(Boolean).join(' · ')||'Author unavailable'
          meta.textContent=text(row.category)||text(row.version)
          state.textContent=text(row.updateStatus)||text(row.status)||text(row.version)
          state.title=state.textContent
          state.classList.toggle('mv-update',!!row.updateStatus)
          if(row.updateStatus&&row.status)add(state,'small','',text(row.status))
          mounted.set(i,option)
          spacer.insertBefore(option,previous?previous.nextSibling:spacer.firstChild)
        }
        previous=option
        if(created||sizeChanged)option.setAttribute('aria-setsize',visible.length)
        if(created||(index!==lastSelection&&(i===index||i===lastSelection)))option.setAttribute('aria-selected',i===index)
        if(created||resized){
          option.style.top=i*height+'px'
          option.style.height=height+'px'
        }
      }
      lastSelection=index
      const active=index>=first&&index<end?prefix+index:null
      if(!active)list.removeAttribute('aria-activedescendant')
      else if(list.getAttribute('aria-activedescendant')!==active)list.setAttribute('aria-activedescendant',active)
      return nearEnd
    }
    function showDetails(row){
      // Keep the large scene attached across keyboard selections and resizes.
      // Replace every row-specific node, including any pending thumbnail.
      let banner=detail.firstElementChild
      if(banner?.classList.contains('mv-banner')){
        while(detail.lastElementChild!==banner)detail.lastElementChild.remove()
        for(const child of Array.from(banner.children))if(child!==scene)child.remove()
      }else{
        detail.replaceChildren()
        banner=add(detail,'div','mv-banner')
        if(art)mountScene(banner)
      }
      identity(banner,row)
      const back=add(banner,'button','mv-back','List')
      back.type='button'
      back.onclick=()=>{root.classList.remove('mv-open');list.focus()}
      const facts=add(detail,'div','mv-facts')
      facts.tabIndex=0
      const advice=title==='Installed'&&fileAdvice(gameId,row)
      if(advice){
        const panel=add(facts,'div','mv-guidance mv-check')
        add(panel,'strong','',advice[0])
        add(panel,'span','',advice[1])
      }
      if(row.guidance)add(facts,'div','mv-guidance',row.guidance)
      add(facts,'p','',text(row.description)||'Description unavailable.')
      const fields=add(facts,'dl')
      const field=(name,value)=>{
        const pair=add(fields,'div')
        add(pair,'dt','',name)
        add(pair,'dd','',value||'Unavailable')
      }
      field('Version',text(row.version))
      if(row.updateStatus)field('Update status',text(row.updateStatus))
      if(row.workshopId)field('Workshop ID',text(row.workshopId))
      if(row.modId&&gameId==='pz')field('Mod ID',text(row.modId))
      if(row.providerProjectId||row.projectId)field('Project ID',text(row.providerProjectId||row.projectId))
      if(row.displayFileId||row.providerFileId)field('File ID',text(row.displayFileId||row.providerFileId))
      if(row.confidence)field('Match',text(row.confidence))
      if(row.latestVersion)field('Latest version',text(row.latestVersion))
      if(row.compatible)field('Release supports',text(row.compatible))
      if(row.providerCategory&&row.providerCategory!==row.category)field('Provider category',text(row.providerCategory))
      if(fileSize(row.bytes))field('File size',fileSize(row.bytes))
      if(row.searchName&&row.searchName!==row.name)field('Local name',text(row.searchName))
      field('Game / loader',[text(row.game),text(row.loader)].filter(Boolean).join(' · '))
      if(row.category)field('Category',text(row.category))
      if(row.side)field('Installation',text(row.side))
      if(row.fika)field('Fika',text(row.fika))
      if(row.origin)field('Ownership',text(row.origin))
      field('Required',refs(row.required))
      field('Optional',refs(row.optional))
      field('Conflicts',refs(row.conflicts))
      field('Downloads',downloads(row.downloads))
      if(row.providerMeta){
        field('Source',row.source||'Unavailable')
        add(facts,'small','mv-cover-note','Cover unavailable').hidden=!!banner.querySelector('.mv-thumb img')
      }
      if(row.status)add(facts,'small','',row.status)
      const controls=actions?.(row)
      if(controls)add(detail,'div','mv-actions').append(controls)
    }
    function reveal(){
      const top=index*height
      if(top<list.scrollTop)list.scrollTop=top
      else if(top+height>list.scrollTop+list.clientHeight)list.scrollTop=Math.max(0,top+height-list.clientHeight)
    }
    function choose(next,open=false){
      if(!visible.length)return
      index=Math.min(Math.max(0,next),visible.length-1)
      const row=visible[index]
      selected=row.id
      reveal();draw(true);showDetails(row)
      if(open){
        root.classList.add('mv-open')
        const back=detail.querySelector('.mv-back')
        if(back.offsetWidth)back.focus()
        else list.focus({preventScroll:true})
      }
      onSelect?.(row)
    }
    list.onclick=e=>{
      const option=e.target.closest('.mv-row')
      if(!option)return
      const i=Number(option.dataset.index)
      if(mounted.get(i)!==option||option.dataset.id!==String(visible[i]?.id))return
      choose(i,true)
    }
    list.onkeydown=e=>{
      const page=Math.max(1,Math.floor(list.clientHeight/height))
      const next={ArrowUp:index-1,ArrowDown:index+1,Home:0,End:visible.length-1,PageUp:index-page,PageDown:index+page,Enter:index,' ':index}[e.key]
      if(typeof next==='number'){e.preventDefault();choose(next,e.key==='Enter'||e.key===' ')}
    }
    async function continueList(){
      if(!more||loading)return
      loading=true
      list.setAttribute('aria-busy','true')
      // Keep the focused list and its selection mounted during pagination.
      // The provider does not supply a final item count.
      const current=count.textContent
      const pending=current+' · Loading more…'
      count.textContent=pending
      try{
        const next=await more()
        if(!root.isConnected||!next?.length)return
        rows.push(...next)
        if(!filters.oninput){
          count.textContent=format.format(rows.length)
          draw(true)
        }else root.refreshMetadata()
      }finally{
        loading=false
        if(count.textContent===pending)count.textContent=current
        list.removeAttribute('aria-busy')
      }
    }
    root.loadMore=continueList
    list.onscroll=()=>{
      if(!frame)frame=requestAnimationFrame(()=>{
        frame=0
        if(root.isConnected&&draw())continueList()
      })
    }
    // The observer is owned by this list. No global collection retains replaced windows.
    let observedHeight=0
    // Keep the outer frame live during a drag. Coalesce the two grids'
    // geometry into a single pending update and always apply the latest size.
    let size,pending
    function fit(){
      pending=0
      if(!root.isConnected)return
      pane.style.width=size.width+'px'
      pane.style.height=size.height+'px'
    }
    const band=w=>w>1000?2:w>710?1:0
    const observer=new ResizeObserver(entries=>{
      if(!root.isConnected)return
      const box=entries.find(item=>item.target===viewportBox)
      if(box){
        const last=size
        size=box.contentRect
        // A pointer drag can cross a breakpoint twice in one gesture.
        // Keep the same bounded cadence instead of forcing an extra reflow.
        if(!last||!last.width||!last.height||
            (band(last.width)!==band(size.width)&&!root.closest('.is-dragging'))||
            Math.abs(size.width-last.width)>64||Math.abs(size.height-last.height)>64){
          clearTimeout(pending)
          fit()
        }else if(!pending)pending=setTimeout(fit,32)
      }
      // Width changes reflow labels, but the virtual row pitch stays fixed.
      // Consume the measured height before updating the scene.
      const entry=entries.find(item=>item.target===list)
      if(entry){
        const viewport=Math.round(entry.contentRect.height)
        if(viewport&&viewport!==observedHeight)draw(false,viewport)
        observedHeight=viewport
      }
      prepareScene()
    })
    observer.observe(viewportBox)
    observer.observe(list)
    // A narrow reopened window can show only the detail pane.
    observer.observe(detail)
    function paint(initial){
      clearRows()
      root.classList.remove('mv-open')
      count.textContent=format.format(visible.length)
      list.hidden=detail.hidden=!visible.length
      message.hidden=!!visible.length
      if(!visible.length){
        detail.replaceChildren()
        list.removeAttribute('aria-activedescendant')
        message.textContent=rows.length?'No matches. Clear the search or adjust the filters.':empty||'No mods available.'
        return
      }
      index=visible.findIndex(r=>r.id===selected)
      const changed=index<0
      if(changed)index=0
      const row=visible[index]
      selected=row.id
      list.scrollTop=0
      draw(true);reveal();draw();showDetails(row)
      if(changed&&!initial)onSelect?.(row)
    }
    if(search&&(search===true||rows.length)){
      const label=add(filters,'label')
      label.hidden=search!==true
      icon(label,'search')
      const input=add(label,'input','mv-search')
      input.type='search';input.placeholder='Search mods or authors'
      input.setAttribute('aria-label',input.placeholder)
      const unique=key=>[...new Set(rows.map(row=>text(row[key])).filter(Boolean))].sort()
      const categories=unique('category'),loaders=unique('loader')
      const category=dropdown(filters,'Category',['All categories',...categories])
      category.hidden=!categories.length||search==='provider'
      const sort=dropdown(filters,'Sort by',rows.some(row=>row.downloads!=null)?['Default order','Name','Downloads']:['Default order','Name'])
      const loader=dropdown(filters,'Loader',['All loaders',...loaders])
      loader.hidden=!loaders.length||search==='provider'
      const states=title==='Installed'?['Enabled','Disabled','Missing'].filter(value=>rows.some(r=>r.status===value)):[]
      const state=states.length?dropdown(filters,'File status',['All states',...states]):null
      let indexed=rows.length
      filters.oninput=()=>{
        // Later pages can introduce new categories. Keep the active filters and scroll position.
        if(indexed<rows.length){
          for(const [control,key,known] of [[category,'category',categories],[loader,'loader',loaders]]){
            for(const row of rows.slice(indexed)){
              const value=text(row[key])
              if(value&&!known.includes(value)){known.push(value);add(control,'option','',value)}
            }
            control.hidden=!known.length||search==='provider'
          }
          indexed=rows.length
        }
        const query=input.value.trim().toLowerCase()
        visible=!query&&!category.selectedIndex&&!loader.selectedIndex&&!sort.selectedIndex&&!state?.selectedIndex?rows:
          rows.filter(row=>(!query||[row.name,row.author,row.searchName,row.providerProjectId,row.displayFileId||row.providerFileId,row.workshopId,row.modId,row.providerCategory].map(text).join(' ').toLowerCase().includes(query))&&
          (!state?.selectedIndex||row.status===state.value)&&
          (!category.selectedIndex||text(row.category)===category.value)&&(!loader.selectedIndex||text(row.loader)===loader.value))
        if(sort.selectedIndex===1)visible.sort((a,b)=>text(a.name).localeCompare(text(b.name)))
        if(sort.selectedIndex===2)visible.sort((a,b)=>(Number(b.downloads)||0)-(Number(a.downloads)||0))
        paint(false)
      }
    }else filters.remove()
    root.refreshMetadata=()=>{
      const top=list.scrollTop,open=root.classList.contains('mv-open')
      const previous=selected,facts=detail.querySelector('.mv-facts'),offset=facts?.scrollTop
      const focused=facts===document.activeElement
      if(filters.oninput)filters.oninput()
      else paint(false)
      if(open&&visible.length)root.classList.add('mv-open')
      if(previous===selected&&visible.length){
        const updated=detail.querySelector('.mv-facts')
        if(updated&&offset)updated.scrollTop=offset
        if(focused)updated?.focus({preventScroll:true})
        list.scrollTop=top
      }
      draw(true)
    }
    paint(true)
    diagnostics('DEBUG','Rendered '+rows.length+' mod records using a windowed list.')
    diagnostics('PERF','Mod catalog initial render',performance.now()-start)
    return root
  }
  window.eccModView=Object.freeze({tabs,catalog,fileSize})
})()
;globalThis.eccScriptTrace?.('finish','mod-view.js')
