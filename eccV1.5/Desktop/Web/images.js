;globalThis.eccScriptTrace?.('start','images.js');
window.eccFieldHelp?.register('tools',{
  imageSource:{purpose:"Browse to the installed game client folder or use Auto-detect to find images for item previews.",rule:"Required for repair. Choose an existing local folder below the drive root.",blank:"Blank allows detection only.",default:"Empty",example:"D:\\Games\\ProjectZomboid",effect:"Repair refreshes the cache without restarting.",source:"Desktop/DesktopImages.ps1 · Invoke-DesktopImageAction",depends:"Wait for detection or repair to finish before changing folders."},
  curseKey:{purpose:"Use your CurseForge developer key for mod searches on this Windows account.",rule:"Optional override. Use 1–512 printable ASCII characters without spaces.",blank:"Blank cannot be saved. Clear override restores the profile or global key.",default:"No override",example:"A key copied from your account",effect:"Save, test and retry the search. No restart.",source:"Desktop/Host/GameToolChannel.cs · CurseKey",depends:"Wait for the current key operation to finish before editing."}
});
// Retain the same controls across status repaints. A profile revision owns its own requests.
const settingsImageState=new WeakMap()
// Some catalog records describe models or a generic movable, with no separate sprite.
const catalogSymbols=new Map([
  ['Base.Moveable','M4 8l8-4 8 4v9l-8 4-8-4zM4 8l8 4 8-4M12 12v9M2 3h5M2 3v5M22 21h-5M22 21v-5'],
  ['minecraft:dragon_head','M4 10L2 3l6 4h8l6-4-2 7v6h-3v5H7v-5H4zM7 16h10M7 11l3 1m7-1-3 1M10 18v1m4-1v1'],
  ['minecraft:amethyst_bud','M3 11l5 2 4-11 4 11 5-2-4 10H7zM8 13l4 8 4-8M12 2v19'],
  ['minecraft:generated','M2 8l10-5 10 5-10 5zM2 12l10 5 10-5M2 16l10 5 10-5'],
  ['minecraft:handheld','M4 20l8-8M9 9l6 6M12 10l6-7h3v3l-7 6M3 18l3 3'],
  ['minecraft:handheld_mace','M4 20l10-10M8 7l5-5 9 9-5 5zM3 18l3 3'],
  ['minecraft:handheld_rod','M4 21L17 3l4 14m-4 0a2 2 0 0 0 4 0M7 16l3 2'],
  ['minecraft:spear_in_hand','M3 21L16 8M12 8l9-5-5 9zM5 16l3 3'],
  ['minecraft:spyglass_in_hand','M3 15l5 6 5-5-5-6zM8 10l9-7 5 6-9 7M15 5l5 6']
])
window.gameImages={
  hasArtwork:row=>!!row.thumbnail||catalogSymbols.has(row.id),
  settingsPanel(p){
    if(!settingsImageState.has(p))settingsImageState.set(p,{})
    return this.panel(p,settingsImageState.get(p),()=>{})
  },
  icon(button,row){
    const slot=document.createElement('span')
    slot.className='gt-art'+(row.kind==='Vehicle'?' gt-art-vehicle':'')
    const fallback=button.querySelector('.icon')
    if(fallback)slot.append(fallback)
    button.prepend(slot)
    if(!row.thumbnail?.startsWith('data:image/png;base64,')){
      if(catalogSymbols.has(row.id)){
        const symbol=document.createElementNS('http://www.w3.org/2000/svg','svg')
        symbol.setAttribute('viewBox','0 0 24 24')
        symbol.setAttribute('aria-hidden','true')
        symbol.setAttribute('class','gt-symbol')
        const path=document.createElementNS(symbol.namespaceURI,'path')
        path.setAttribute('d',catalogSymbols.get(row.id))
        symbol.append(path)
        slot.replaceChildren(symbol)
        button.dataset.tip+=' · ECC symbol · No standalone game sprite.'
        return
      }
      button.dataset.tip+=row.imageError?' · Preview unreadable. Repair Game Images.':' · No cached image.'
      return
    }
    const img=document.createElement('img')
    img.className='gt-thumbnail'
    img.alt=''
    img.decoding='async'
    img.loading='lazy'
    img.draggable=false
    img.onerror=()=>{
      img.remove()
      button.dataset.tip+=' · Unable to display preview. Repair Game Images.'
      window.eccDiagnostic?.('ERROR','Game Images','A catalog thumbnail could not be displayed.')
    }
    img.onload=()=>fallback?.remove()
    img.src=row.thumbnail
    slot.append(img)
  },
  panel(p,s,loadCatalog){
    const key=JSON.stringify([p.prefix,p.setup.revision,p.id])
    if(s.images?.key===key){
      s.images.reload=loadCatalog
      return s.images.panel
    }
    const create=(tag,text='')=>Object.assign(document.createElement(tag),{textContent:text})
    const panel=create('details'),controls=create('div'),source=create('input'),message=create('div')
    const owner=s.images={key,panel,reload:loadCatalog}
    const current=()=>owner===s.images&&key===JSON.stringify([p.prefix,p.setup.revision,p.id])
    const report=(level,text,ms)=>window.eccDiagnostic?.(level,'Game Images',text,ms)
    let active='',id='',tried=false
    controls.className='gt-row'
    panel.className='gt-images'
    source.placeholder='Local client folder'
    source.setAttribute('aria-label','Image source folder')
    message.setAttribute('role','status')
    message.className='gt-talk'
    panel.append(create('summary','Game Images'),controls,message)
    controls.append(source)
    window.eccFieldHelp?.(source,'imageSource',{host:panel})
    const button=(label,fn)=>{
      const b=create('button',label)
      b.type='button'
      b.onclick=fn
      controls.append(b)
      return b
    }
    const detect=button('Auto-detect',()=>start('detect'))
    const browse=button('Browse…',()=>window.browseProfileFolder(browse,source,error=>message.textContent=error))
    const repair=button('Build / Repair Game Images',()=>start('repair'))
    const cancel=button('Cancel',async()=>{
      const pending=id
      cancel.disabled=true
      try{
        const {result}=await request('cancel',pending)
        if(pending===id&&current())message.textContent=result.message
      }catch(error){
        if(pending===id&&current()){message.textContent=error.message;cancel.disabled=false}
      }
    })
    function render(){
      detect.disabled=browse.disabled=source.disabled=!!active
      repair.disabled=!!active||!source.value.trim()
      cancel.hidden=active!=='repair'
      cancel.disabled=false
    }
    source.oninput=()=>{
      message.textContent='Source changed. Repair to update cached previews.'
      render()
    }
    const request=(action,imageId,progress)=>window.toolRequest('catalog',p,{
      tab:'Items',offset:0,imageAction:action,imageId,source:source.value.trim()
    },progress)
    async function start(action){
      if(active||!current())return
      const started=performance.now()
      report('DEBUG',action+' requested')
      active=action
      id=crypto.randomUUID().replaceAll('-','')
      render()
      message.textContent=action==='repair'?'Preparing local images…':'Looking for installed client assets…'
      try{
        const {result}=await request(action,id,({step,done,total})=>{
          if(!current()||!active)return
          if(step==='Installing')cancel.disabled=true
          if(!cancel.disabled||step==='Installing')message.textContent=step+(total?' '+done+' / '+total:'…')
        })
        if(!current())return
        if(action==='detect')source.value=result.source||''
        message.textContent=result.message+(action==='repair'&&result.source?' Source — '+result.source:'')
        report('CONTEXT',action+' returned'+(result.cancelled?' after cancellation':result.images!=null?' with '+result.images+' images':''))
        if(result.images!=null){
          const commands=p.tools?.['Server Commands']
          if(commands&&commands!==s){commands.loaded=null;if(!commands.busy)commands.paint?.()}
          s.loaded=null
          if(panel.isConnected&&!s.busy)owner.reload()
        }
      }catch(error){
        if(current())message.textContent=error.message
        report('CONTEXT',action==='detect'?'ECC could not confirm the installed client image source.':'The image repair result is unknown. Some files may have changed.');report('ERROR',action+' failed. Check the installed client folder and its permissions, then select Auto-detect to verify the source.')
      }finally{
        active=id=''
        render()
        report('PERF',action+' elapsed',performance.now()-started)
      }
    }
    panel.ontoggle=()=>{
      if(panel.open&&!tried){tried=true;start('detect')}
    }
    render()
    return panel
  }
}
;globalThis.eccScriptTrace?.('finish','images.js');

