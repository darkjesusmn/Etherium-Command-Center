'use strict'
;globalThis.eccScriptTrace?.('start','tools.js');
// Native tools use the host bridge. Browser-only tools retain the isolated preview.
const commandApps={'Item Spawner':'Items','Vehicle Spawner':'Vehicles','Modded Spawner':'Modded','Connection Checks':'Checks'}
// File handles never belong in serialized profiles or request payloads. Keep a
// handle only while its review can be recalculated with optional dependencies.
const modPreviewFiles=new WeakMap()
function vehicleIllustration(index){
  const paint=['#89b1d7','#db543d','#e5e5e9','#79aca3'][index]
  const roof=['M11 17L20 8H38L48 17','M22 17V7H36L46 17','M4 17V4H42L49 17','M6 17V8H38L49 17'][index]
  const glass=['M15 16L21 10H29V16ZM31 10H37L44 16H31Z','M25 16V9H35L42 16Z','M33 16V6H41L46 16Z','M9 16V10H27V16ZM29 16V10H37L45 16Z'][index]
  return '<svg class="gt-vehicle" viewBox="0 0 64 32" aria-hidden="true"><path fill="'+paint+'" d="'+roof+'Z M4 17H50L60 20V26H2V20Z"/>'+
    '<path fill="#142943" d="'+glass+'"/><path stroke="#fff" opacity=".55" d="M5 18H48"/><path stroke="#ffdf80" stroke-width="3" d="M56 21H60"/>'+
    '<path stroke="#b31d39" stroke-width="3" d="M3 21H6"/><path stroke="#29344b" d="M2 25H60"/>'+
    [14,49].map(x=>'<circle cx="'+x+'" cy="25" r="5.5" fill="#08111e" stroke="#537298"/><circle cx="'+x+'" cy="25" r="2.5" fill="#aec3db"/>').join('')+'</svg>'
}

function updateGameTools(p){
  if(nativeProfiles){
    if(p.tools){delete p.tools.roster;delete p.tools.target}
    document.querySelectorAll('.window .gt').forEach(panel=>panel.refreshTool?.(p))
    return
  }
  const fika=p.tools?.['Fika Headless']
  if(fika){
    fika.clients=[]
    if(p.online&&fika.auto&&fika.detect){
      fika.pid=(fika.pid||28000)+1
      fika.clients.push(fika.pid)
    }
  }
  const consoleState=p.tools?.['Telnet Console']
  if(consoleState)consoleState.connected=false
  document.querySelectorAll('.window .gt').forEach(panel=>panel.refreshTool?.(p))
}

function gameToolBanner(body,p,name,el,group){
  if(name==='Hytale Manager'||name==='Mods & Workshop')return
  const title={mc:'Minecraft',hy:'Hytale',pz:'Project Zomboid',dz:'7 Days to Die',vh:'Valheim',sf:'Satisfactory',pw:'Palworld',spt:'SPT'}[p.id]||p.profile
  body.dataset.game=p.id
  body.append(group('gt-banner',el('strong','',title),el('small','',p.prefix||name),
    el('span',p.online?'gt-connected':'',p.online?'Online':'Offline')))
}
// Only remember catalog identities. Never store a player's name, a draft or executable syntax.
function gameCatalogShelf(p,s,selected,recall,{el,group,btn}){
  const space=['ecc.catalog',nativeProfiles?'host':'preview',p.prefix,p.id,s.tab,s.tab==='Modded'?s.modKind||'Item':''].join('.')
  const memory=s.shelves??=new Map()
  if(!memory.has(space)){
    let saved
    if(!window.eccLan)try{saved=JSON.parse(localStorage.getItem(space))}catch{}
    const read=key=>Array.isArray(saved?.[key])?saved[key].filter(v=>typeof v==='string'&&v.length<=128).slice(0,24):[]
    memory.set(space,{stars:read('stars'),recent:read('recent')})
  }
  const data=memory.get(space)
  const menu=el('select')
  menu.setAttribute('aria-label','Favorites and recent selections')
  const warning=el('small','gt-talk')
  const favorite=btn('Favorite',()=>{
    const id=selected()
    if(!id||id.length>128)return
    if(data.stars.includes(id))data.stars=data.stars.filter(v=>v!==id)
    else if(data.stars.length<24)data.stars.unshift(id)
    else{warning.textContent='Remove a favorite to make room.';return}
    save()
  })
  function save(){
    warning.textContent=''
    if(!window.eccLan)try{localStorage.setItem(space,JSON.stringify(data))}catch{warning.textContent='Saved for this session only.'}
    refresh()
  }
  function refresh(){
    const id=selected(),starred=data.stars.includes(id)
    favorite.disabled=!id||id.length>128
    favorite.textContent=starred?'★ Favorited':'☆ Favorite'
    favorite.setAttribute('aria-pressed',String(starred))
    menu.replaceChildren(new Option('Favorites & recent',''))
    for(const [label,items] of [['Favorites',data.stars],['Recently selected',data.recent]]){
      if(!items.length)continue
      const group=el('optgroup');group.label=label
      for(const item of items)group.append(new Option(item,item))
      menu.append(group)
    }
    menu.disabled=!data.stars.length&&!data.recent.length
  }
  menu.onchange=()=>{const id=menu.value;menu.value='';if(id)recall(id)}
  function remember(){
    const id=selected()
    if(!id||id.length>128)return
    data.recent=[id,...data.recent.filter(v=>v!==id)].slice(0,10)
    save()
  }
  refresh()
  return {node:group('gt-row gt-shelf gt-details',menu,favorite,warning),refresh,remember}
}
function renderGameTool(body,name,p,log,lan=null){
  const tools=p.tools??={}
  const s=lan?{}:tools[name]??={}
  // Each spawner keeps the recipient shown next to its own command.
  const state=commandApps[name]?(s.recipients??={}):tools
  const cmd=name==='Server Commands'||!!commandApps[name]
  body.refreshTool=current=>{
    if(current===p&&(cmd||['Players','Fika Headless','Telnet Console','Hytale Manager'].includes(name)))draw()
  }
  const online=()=>p.online
  const roster=()=>Array.from({length:p.online?p.players:0},(_,i)=>['Survivor94','RogueNova','MinerFox','Alex','Sky','Aspen','Chloe','Finn'][i]||'Player'+(i+1))
  const signal=type=>body.dispatchEvent(new CustomEvent(type,{bubbles:true}))
  const el=(tag,cls='',text='')=>{
    const e=document.createElement(tag)
    e.className=cls
    e.textContent=text
    return e
  }
  const group=(cls,...nodes)=>{
    const e=el('div',cls)
    e.append(...nodes.filter(Boolean))
    return e
  }
  const row=(...nodes)=>group('gt-row',...nodes)
  const grid=(...nodes)=>group('gt-grid',...nodes)
  const read=(key,value)=>group('gt-read',el('small','',key),el('strong','',value))
  const btn=(label,fn,cls='',enabled=true,glyph)=>{
    const b=el('button',cls,label)
    b.type='button'
    if(glyph)b.insertAdjacentHTML('afterbegin',ico(glyph))
    b.disabled=!enabled
    b.onclick=fn
    return b
  }
  const input=(label,value='',type='text')=>{
    const f=el('input')
    f.type=type
    f.setAttribute('aria-label',label)
    f.placeholder=label
    f.value=value
    return f
  }
  const select=(label,choices,current)=>{
    const f=el('select')
    f.setAttribute('aria-label',label)
    for(const v of choices)f.add(new Option(v,v,false,v===current))
    return f
  }
  const field=(label,ctrl)=>{
    const e=el('label','gt-field',label)
    e.append(ctrl)
    return e
  }
  const status=el('output','gt-status')
  status.setAttribute('role','status')
  const note=(msg,warn=false)=>{
    status.textContent=msg
    status.classList.toggle('warn',warn)
    if(status.isConnected)status.scrollIntoView({block:'nearest'})
  }
  const result=msg=>{
    log(msg,'INFO')
    draw()
    note(msg)
  }
  function ask(question,yes,fn,cancel=draw){
    const confirm=group('gt-alert gt-prompt',el('div','',question),btn('Cancel',cancel),btn(yes,fn,'primary'))
    body.replaceChildren(confirm,status)
    confirm.querySelector('button').focus()
  }
  function tabs(opts){
    if(commandApps[name]||name==='Hytale Mods'){s.tab=commandApps[name]||'Mods';return}
    if(!opts.includes(s.tab))s.tab=opts[0]
    body.append(group('gt-tabs',...opts.map(t=>btn(t,()=>{s.tab=t; s.choice=0; draw()},s.tab===t?'on':''))))
  }
  function players(){
    const list=roster()
    body.append(row(el('strong','gt-grow',list.length+' / '+p.capacity+' players'),btn('Refresh players',draw,'',true,'refresh')))
    if(!list.length)body.append(el('p','gt-talk',p.online?'No players connected.':'Server offline.'))
    list.forEach((player,i)=>body.append(row(el('span','gt-read gt-grow',player+'  ·  '+(24+7*i)+' ms'),btn(state.target===player?'Targeted':'Target',()=>{
      state.target=player
      body.dispatchEvent(new CustomEvent('open-app',{detail:'Server Commands'}))
      body.closest('#desk')?.querySelector('[data-name="Server Commands"] .gt')?.refreshTool(p)
      draw()
      note('Selected '+player+' for Server Commands.')
    },state.target===player?'on':''))))
  }
  function commands(){
    const catalog={
      mc:['list','save-all','time set day','weather clear','difficulty normal','say Welcome'],
      pz:['players','save','showoptions','help','servermsg Welcome','checkModsNeedUpdate'],
      vh:['Players','Save world','Show bans','Broadcast'],
      pw:['/ShowPlayers','/Save','/Info','/Broadcast Welcome'],
      sf:['Server state','List saves','Save game','Health check'],
      dz:['listplayers','saveworld','gettime','say Welcome','version','help'],
      hy:['/who','/help','/version','/say Welcome'],spt:['Session status','Connected clients','Fika status','Server version']
    }
    const groups={Commands:catalog[p.id]||['status']}
    if(p.id==='mc')groups.Items=['diamond','iron_ingot','torch','bread','bow','apple']
    if(p.id==='pz')Object.assign(groups,{
      Items:['Axe','Hammer','Nails','Bandage','WaterBottle','BaseballBat'],
      Vehicles:['CarNormal','PickUpTruck','Van','CarStationWagon'],
      Modded:['Camping.Tent','Camping.Lantern','Camping.Backpack','Camping.Stove','Workshop.Wrench']
    })
    if(p.id==='hy')groups.Items=['Wood_Log_Oak','Ingredient_Stick','Food_Apple','Rock_Stone']
    s.tab=commandApps[name]||'Commands'
    if(s.tab==='Checks'){
      body.append(read('Connection diagnostics','Offline preview · no server requests'),
        grid(...['PID','STDIN','RCON','Telnet','API','REST'].map(route=>btn('Test '+route,()=>{
          note(route+' · simulated only · '+(online()?'sample server online':'server offline'))
        }))))
      return
    }
    const spawn=s.tab!=='Commands', vehicle=s.tab==='Vehicles'
    const choices=groups[s.tab]
    s.choice??=0
    const users=roster()
    if(!users.includes(state.target))state.target=users[0]
    const target=select('Online player',users.length?users:['No online players'],state.target)
    target.disabled=!users.length
    const manual=input('Manual player or ID',s.manual||'')
    const qty=input('Quantity',s.qty??1,'number')
    qty.className='gt-qty'
    qty.min=1;qty.max=99
    const line=input('Command to send',s.draft??'')
    line.oninput=()=>{s.draft=line.value;s.recipient=null}
    const code=el('code','gt-code gt-grow')
    const insert=btn('Insert command',()=>{
      if(!command())return
      line.value=s.draft=command()
      s.recipient=spawn&&!manual.value.trim()?state.target:null
      line.focus()
    })
    const quantityOK=()=>vehicle||!!qty.value&&qty.validity.valid
    function command(){
      const item=choices[s.choice]
      if(!item)return ''
      if(!spawn)return item
      const player=manual.value.trim()||state.target
      if(!player||!quantityOK()||/["\\\x00-\x1f;{}]/.test(player))return ''
      if(p.id!=='pz'&&/\s/.test(player))return ''
      if(vehicle)return 'addvehicle Base.'+item+' "'+player+'"'
      if(p.id==='mc')return 'give '+player+' minecraft:'+item+' '+qty.value
      if(p.id==='hy')return '/give '+player+' '+item+' '+qty.value
      return 'additem "'+player+'" '+(s.tab==='Items'?'Base.':'')+item+' '+qty.value
    }
    function preview(){
      code.textContent=command()||'Select an online player and valid quantity.'
      insert.disabled=!command()
    }
    target.onchange=()=>{s.manual=manual.value='';state.target=target.value;preview()}
    manual.oninput=()=>{s.manual=manual.value;preview()}
    qty.oninput=()=>{s.qty=qty.value;preview()}
    const mod=s.tab==='Modded'
    const categories=choices.map((item,i)=>mod?item.split('.')[0]:vehicle?['Cars','Trucks','Vans','Cars'][i]:
      p.id==='pz'?(spawn?['Tools','Tools','Materials','Medical','Food','Weapons']:['Players','World','World','Help','Messaging','Mods'])[i]:s.tab)
    const search=input(vehicle?'Search vehicle models':'Search '+s.tab.toLowerCase(),'','search')
    const category=select(mod?'Mod':'Category',[mod?'All mods':'All categories',...new Set(categories)])
    const list=group('gt-grid gt-cards '+(spawn?'gt-inventory':'gt-actions'))
    const shelf=gameCatalogShelf(p,s,()=>choices[s.choice],id=>{
      search.value='';category.selectedIndex=0;s.choice=choices.indexOf(id);renderCards()
      cards[s.choice]?.focus()
    },{el,group,btn})
    const detail=read(spawn?'Selection':'Command details','')
    const descriptions=['List connected players','Save the current world','Show server settings','List available commands','Send a message to all players','Check for mod updates']
    const cards=choices.map((item,i)=>{
      const label=vehicle?['Sedan','Pickup','Van','Wagon'][i]:item.split('.').pop().replaceAll('_',' ')
      const glyph=vehicle?'car':spawn?(item.includes('Tent')?'tent':item.includes('Backpack')?'pack':'mods'):'terminal'
      const pick=btn(label,()=>{s.choice=i;renderCards();shelf.remember()},'',true,vehicle?null:glyph)
      if(vehicle)pick.insertAdjacentHTML('afterbegin',vehicleIllustration(i))
      if(p.id==='pz'&&s.tab==='Items'){
        pick.querySelector('svg')?.remove()
        pick.prepend(el('span','gt-sample-art',['🪓','🔨','🔩','🩹','💧','⚾'][i]))
      }
      pick.append(el('small','gt-talk',vehicle?'Base.'+item:categories[i]))
      return pick
    })
    function renderCards(){
      const query=search.value.trim().toLowerCase()
      const visible=cards.filter((card,i)=>(!category.selectedIndex||categories[i]===category.value)&&
        (card.textContent+' '+choices[i]).toLowerCase().includes(query))
      if(!visible.includes(cards[s.choice]))s.choice=cards.indexOf(visible[0])
      for(const [i,card] of cards.entries())card.classList.toggle('on',s.choice===i)
      if(list.firstChild!==visible[0]||list.childElementCount!==visible.length||visible.some((card,i)=>list.children[i]!==card)){
        list.replaceChildren(...visible)
        if(!visible.length)list.append(el('small','gt-talk','No matches. Clear search or change the filter.'))
      }
      detail.lastChild.textContent=s.choice<0?'No selection':!spawn&&p.id==='pz'?descriptions[s.choice]:choices[s.choice]
      shelf.refresh()
      preview()
    }
    search.oninput=category.onchange=()=>{
      const start=performance.now()
      const trace=(level,message,ms)=>window.eccDiagnostic?.(level,'Game tools',message,ms)
      trace('DEBUG','Filtering preview catalog')
      try{
        renderCards()
        trace('CONTEXT',s.tab+' preview · '+list.querySelectorAll('button').length+' matches')
      }catch(error){
        trace('ERROR','Preview filter failed')
        throw error
      }finally{
        trace('PERF','Preview catalog filter',performance.now()-start)
      }
    }
    body.append(row(search,category),shelf.node,list,detail)
    if(spawn)body.append(row(target,btn('Refresh',draw,'',true,'refresh'),manual,!vehicle&&'Qty',!vehicle&&qty))
    renderCards()
    body.append(row(code,insert))
    function send(){
      if(!online())return note('Server offline. Command kept as a draft.',true)
      if(!line.value.trim())return note('Insert or enter a command.',true)
      if(s.recipient&&!roster().includes(s.recipient))return note('Selected player disconnected. Refresh and choose again.',true)
      const sent=line.value.trim()
      log('Simulated command · '+sent,'INFO')
      const response=/^(list|players|\/ShowPlayers|listplayers|\/who)$/i.test(sent)?roster().join(', ')||'No players online':'Simulated · '+sent
      note(response)
      line.value=s.draft=''
      s.recipient=null
    }
    line.onkeydown=e=>{if(e.key==='Enter')send()}
    body.append(row(line,btn('Send',send,'primary',true,'send')))
  }


  function modList(initial){
    const workshop=p.id==='pz'
    s.mods??=initial.map(title=>({title,enabled:true,notes:'',version:1,source:'Local'}))
    const search=input('Filter mods')
    const list=el('div')
    function render(){
      list.replaceChildren()
      const matches=s.mods.filter(m=>m.title.toLowerCase().includes(search.value.toLowerCase()))
      if(!matches.length)list.append(el('p','gt-talk','No matching mods.'))
      for(const mod of matches){
        list.append(row(el('span','gt-read gt-grow',mod.title+' · v'+mod.version),
          btn(mod.enabled?'Enabled':'Disabled',()=>{mod.enabled=!mod.enabled;render()},mod.enabled?'on':''),
          btn('Details',()=>details(mod))))
      }
    }
    function details(mod){
      const notes=el('textarea','gt-notes')
      notes.placeholder='Notes'
      notes.value=mod.notes
      const back=()=>{
        if(notes.value===mod.notes)return draw()
        const editor=Array.from(body.childNodes)
        ask('Discard unsaved notes for '+mod.title+'?','Discard',draw,()=>{
          body.replaceChildren(...editor)
          notes.focus()
        })
      }
      const source=read('Source',mod.source)
      const match=input(workshop?'Search Workshop':'Search CurseForge',mod.title.replace(/\.(jar|zip)$/i,''))
      const candidate=el('div')
      const link=()=>{
        const name=match.value.trim()
        if(!name||!initial.some(title=>title.toLowerCase().includes(name.toLowerCase())))return candidate.replaceChildren(el('small','','No sample matches.'))
        const options=initial.filter(title=>title.toLowerCase().includes(name.toLowerCase()))
        candidate.replaceChildren(...options.map(title=>btn('Link '+title,()=>{
          mod.source=(workshop?'Steam Workshop · ':'CurseForge · ')+title
          source.lastChild.textContent=mod.source
          candidate.replaceChildren()
        })))
      }
      body.replaceChildren(row(btn('Back',back),el('strong','gt-grow',mod.title)),source,
        row(match,btn('Search',link)),candidate,notes,row(
          btn('Save notes',()=>{mod.notes=notes.value;note('Notes saved for this session.')},'primary'),
          btn('Update',()=>ask('Keep a backup of '+mod.title+' and install its sample update?','Update',()=>{
            s.backup={...mod}
            mod.version++
            mod.notes=notes.value
            result('Updated '+mod.title+' · backup retained')
          })),
          btn('Remove',()=>ask('Move '+mod.title+' to recovery?','Remove',()=>{
            s.backup={...mod,notes:notes.value}
            s.mods.splice(s.mods.indexOf(mod),1)
            result('Moved '+mod.title+' to recovery')
          }))),status)
    }
    search.oninput=render
    const add=()=>body.replaceChildren(
      el('strong','','Add local mods · simulation'),
      el('p','gt-talk','Choose sample files. No files are read from your computer.'),
      ...(workshop?['Riverside Map.zip','Trailer Pack.zip','Vehicle Repair.zip','Readme.txt']:['Wild Lands.jar','Better Storage.zip','Atlas.jar','Readme.txt']).map(title=>{
        const box=input(title,title,'checkbox')
        const label=el('label','gt-auto')
        label.append(box,title)
        return label
      }),row(btn('Cancel',draw),btn('Add selected',()=>{
        const picks=[...body.querySelectorAll('input:checked')].map(i=>i.value)
        if(!picks.length)return note('Choose at least one sample file.',true)
        if(picks.some(v=>!/\.(jar|zip)$/i.test(v)))return note(workshop?'Choose a ZIP archive.':'Unsupported file. Choose a JAR or ZIP.',true)
        if(picks.some(v=>s.mods.some(m=>m.title===v)))return note('Already installed. Deselect duplicate files.',true)
        for(const title of picks)s.mods.push({title,source:'Local',version:1,notes:'',enabled:true})
        result('Added '+picks.length+' sample mods')
      },'primary')),status)
    body.append(row(search,btn('Add local mods',add,'',true,'plus')),list)
    if(s.backup)body.append(btn('Restore '+s.backup.title,()=>{
      s.mods=s.mods.filter(m=>m.title!==s.backup.title)
      s.mods.push(s.backup)
      s.backup=null
      result('Restored previous mod')
    }))
    render()
  }

  function hytale(){
    s.downloader??=!!p.downloaded
    s.history??=[]
    const event=msg=>{
      s.history.push(msg)
      if(s.history.length>40)s.history.shift()
      result(msg)
    }
    if(s.pending){
      body.append(el('strong','','Downloader authorization'),el('div','gt-talk','In ECC the downloader supplies its own approval link. This preview uses a local simulation.'),
        el('code','gt-code','Downloader · DOWN-5JR2'),btn('Open simulated authorization',()=>{
          body.replaceChildren(el('strong','','Approve downloader access?'),el('p','gt-talk','Downloader code DOWN-5JR2 · no account or browser sign-in required in this preview.'),
            row(btn('Cancel',cancel),btn('Approve',()=>{
              s.pending=false
              s.linked=true
              p.downloaded=true
              s.serverVersion??=1
              signal('installed')
              event('Downloader approved · server files installed and verified. Use Server Control to start.')
            },'primary')))
        },'primary'),btn('Cancel',cancel))
      return
    }
    function cancel(){s.pending=false;event('Authorization canceled · prior installation retained')}
    function authorize(){s.pending=true;event('Waiting for downloader approval')}
    tabs(['Install','Updates','Verify','Live output'])
    if(s.tab==='Mods')return modList(['Wild Lands','Better Storage','Atlas'])
    if(s.tab==='Live output'){
      body.append(el('pre','gt-code gt-log',s.history.join('\n')||'Waiting for downloader activity.'))
      return
    }
    body.append(grid(read('Downloader',s.downloader?'Installed · v'+(s.loaderVersion||1):'Missing'),read('Server files',p.downloaded?'Installed · v'+(s.serverVersion||1):'Not installed')))
    if(s.tab==='Install'){
      body.append(row(btn('Download downloader',()=>{s.downloader=true;event('Downloader ready')},'primary',!s.downloader),
        btn('Start downloader',authorize,'primary',s.downloader&&!p.online)))
      if(s.linked)body.append(btn('Renew authorization',()=>ask('Request a new downloader authorization?','Continue',authorize),'',!p.online))
      body.append(el('p','gt-talk',p.online?'Stop the server before replacing files.':p.downloaded?'Open Server Control to start Hytale. Server authorization uses a separate code.':'Download and start the downloader, then approve its device link.'))
    }else if(s.tab==='Updates'){
      for(const key of ['loader','server']){
        const server=key==='server', label=server?'Server':'Downloader'
        const ready=server?p.downloaded:s.downloader
        const available=(s[key+'Version']||1)<2
        body.append(row(el('strong','gt-grow',label),btn('Check updates',()=>{
          s[key+'Checked']=true
          event(label+(available?' · v2 available':' · up to date'))
        },'',ready),btn('Update',()=>{
          if(server&&p.online)return note('Stop Hytale in Server Control before updating.',true)
          ask('Verify and back up '+label.toLowerCase()+' before replacing it with v2?','Update',()=>{
            if(server&&p.online)return note('Server is running. Stop it first.',true)
            s[key+'Backup']=s[key+'Version']||1
            s[key+'Version']=2
            event(label+' updated and verified · recovery copy retained')
          })
        },'',ready&&s[key+'Checked']&&available)))
      }
    }else{
      body.append(...['HytaleServer.jar','Assets.zip','Server start script'].map(file=>read(file,p.downloaded?'Verified':'Missing')))
      body.append(row(btn('Verify files',()=>event(p.downloaded?'All server files verified':'Missing server files · run downloader')),
        btn('Repair',authorize,'',s.downloader&&!p.online)))
    }
  }

  function saves(){
    const vh=p.id==='vh'
    s.saves??=vh?['Meadows','Mistlands','Ashlands']:['Pioneer · Auto 1','Pioneer · Auto 2','Northern Forest']
    tabs([vh?'Worlds':'Saves'])
    body.append(read('Save management','Managed in game. ECC lists these files for reference only.'))
    for(const item of s.saves)body.append(read(vh?'World':'Save',item))
  }

  function fika(){
    s.clients??=[]
    s.detect??=false
    tabs(['Headless','Paths','Sessions'])
    if(s.tab==='Paths'){
      const path=input('Headless client path',s.path||'')
      body.append(field('Client executable',path),row(
        btn('Auto-detect',()=>path.value='Fika\\Headless\\EscapeFromTarkov.exe'),
        btn('Save path',()=>{
          if(!/\.exe$/i.test(path.value.trim()))return note('Choose an executable path.',true)
          s.path=path.value.trim();s.detect=true;result('Headless path saved')
        },'primary')))
      return
    }
    if(s.tab==='Sessions'){
      if(!s.clients.length)body.append(el('p','gt-talk','No ECC-owned headless clients.'))
      for(const id of s.clients)body.append(row(read('Owned by ECC','PID '+id),btn('Stop client',()=>{
        s.clients=s.clients.filter(v=>v!==id);result('Stopped client '+id)
      })))
      body.append(btn('Clean up owned sessions',()=>ask('Stop all clients launched by ECC?','Stop clients',()=>{
        s.clients=[];result('Cleaned up ECC-owned clients')
      }),'',!!s.clients.length))
      return
    }
    body.append(read('Verify profile · preview','SPT '+(p.online?'online':'offline')+' · Manager '+(s.detect?'detected':'not detected')+' · Auto-start '+(s.auto?'on':'off')),
      grid(read('SPT server',p.online?'Online':'Offline'),read('Headless clients',String(s.clients.length))),
      read('Client executable',s.path||'Not detected'),
      row(btn('Auto-detect',()=>{
        s.path='Fika\\Headless\\EscapeFromTarkov.exe';s.detect=true;result('Sample Fika installation detected')
      }),btn('Start client',()=>{
        if(!p.online)return note('Start SPT in Server Control.',true)
        s.pid=(s.pid||28000)+1
        s.clients.push(s.pid);result('Started client '+s.pid)
      },'primary',s.detect&&p.online)),
      btn('Auto-start with server · '+(s.auto?'On':'Off'),()=>{s.auto=!s.auto;result('Headless preference saved')},s.auto?'on':''))
  }

  function telnet(){
    s.lines??=[]
    if(!p.online)s.connected=false
    const port=input('Telnet port',s.port||8081,'number')
    const line=input('Console command')
    const send=()=>{
      if(!s.connected||!p.online)return note('Connect to an online server.',true)
      if(!line.value.trim())return note('Enter a command.',true)
      const command=line.value.trim()
      s.lines.unshift('> '+command+'\n'+(command==='listplayers'?roster().join(', ')||'No players online':'Simulation accepted'))
      s.lines.length=Math.min(20,s.lines.length)
      result('Telnet · '+command)
    }
    line.onkeydown=e=>{if(e.key==='Enter')send()}
    body.append(row(read('Telnet',s.connected?'Connected':'Disconnected'),port,btn(s.connected?'Disconnect':'Connect',()=>{
      if(!p.online)return note('Start the server first.',true)
      if(!Number.isInteger(+port.value)||port.value<1||port.value>65535)return note('Invalid port.',true)
      s.port=port.value;s.connected=!s.connected;result(s.connected?'Telnet connected':'Telnet disconnected')
    },'primary',p.online)),row(...['listplayers','gettime','saveworld'].map(t=>btn(t,()=>{line.value=t;line.focus()}))),
    row(line,btn('Send',send,'primary',s.connected)),el('pre','gt-code gt-log',s.lines.join('\n')||'No console output yet.'))
  }
  function launchOptions(){
    const java=p.id==='mc'
    const fields=java?[['Java executable','java.exe'],['Server JAR','server.jar'],['Initial RAM (MiB)',2048],['Maximum RAM (MiB)',8192]]:
      [['Server port',8211],['Query port',27015],['RCON port',25575],['Launch flags','-useperfthreads -NoAsyncLoadingThread']]
    const controls=fields.map(([k,v])=>input(k,s.values?.[k]??v,typeof v==='number'?'number':'text'))
    const preview=el('code','gt-code')
    const refresh=()=>{
      const [a,b,c,d]=controls.map(f=>f.value)
      preview.textContent=java?'"'+a+'" -Xms'+c+'M -Xmx'+d+'M -jar "'+b+'" nogui':'PalServer.exe -port='+a+' -queryport='+b+' -RCONPort='+c+' '+d
    }
    controls.forEach((f,i)=>{body.append(field(fields[i][0],f));f.oninput=refresh})
    refresh()
    body.append(preview,row(btn('Revert',draw),btn('Review in Server Manager',()=>{
      if(controls.some(f=>!f.value.trim()||f.type==='number'&&(!Number.isInteger(+f.value)||f.value<1)))return note('Fill in all fields with valid values.',true)
      if(java&&+controls[2].value>+controls[3].value)return note('Initial RAM exceeds the maximum.',true)
      const ports=controls.slice(0,3).map(f=>+f.value)
      if(!java&&(ports.some(v=>v>65535)||new Set(ports).size!==3))return note('Choose three distinct ports from 1 to 65535.',true)
      const [a,b,c,d]=controls.map(f=>f.value.trim())
      const patch=java?{launch:'Managed copy',executable:a,ram:'',args:'-Xms'+c+'M -Xmx'+d+'M -jar "'+b+'" nogui'}:
        {launch:'Managed copy',port:a,remote:c,args:'-port='+a+' -queryport='+b+' -RCONPort='+c+' '+d}
      if(!stageLaunchOptions(p,patch))return note('Store or discard overlapping editor drafts before transferring.',true)
      s.values=Object.fromEntries(fields.map(([label],i)=>[label,controls[i].value]))
      result('Launch draft transferred. Review and save it in Server Manager.')
      body.dispatchEvent(new CustomEvent('open-app',{detail:'Server Manager'}))
    },'primary')))
  }
  function draw(){
    body.classList.add('gt')
    body.replaceChildren()
    gameToolBanner(body,p,name,el,group)
    status.textContent=''
    if(cmd)commands()
    else if(name==='Players')players()
    else if(p.id==='hy')hytale()
    else if(p.id==='vh'||p.id==='sf')saves()
    else if(name==='SPT Mods'||name==='Minecraft Mods')body.append(read(name,'Open ECC on the server PC to manage server mods.'))
    else if(p.id==='spt')fika()
    else if(p.id==='dz')telnet()
    else if(p.id==='pz')modList(['Better Vehicles','Camping Gear','Common Sense'])
    else launchOptions()
    body.append(status)
  }
  if(lan||nativeProfiles)return nativeGameTool(body,name,p,log,{state,s,el,group,row,grid,read,btn,input,select,field,status,note,lan})
  draw()
}

function nativeGameTool(body,name,p,log,ui){
  const {state,s,el,group,row,grid,read,input,select,field,status,note,lan}=ui
  const diagnostic=(level,description,ms)=>window.eccDiagnostic?.(level,'Game tools',description,ms)
  // Local actions can finish without a worker request. Never log arbitrary button
  // captions (player names, paths, catalog entries), event data or exception text.
  function localAction(action,fn){
    const started=performance.now(),context=name+' ['+p.prefix+'] · '+action
    diagnostic('DEBUG',context+' started')
    try{
      const result=fn()
      diagnostic('CONTEXT',context+(s.busy?' dispatched. Waiting for the worker.':' handled locally.'))
      return result
    }catch(error){
      diagnostic('CONTEXT',context+' did not finish in the tool window. A worker request may still be running.');diagnostic('ERROR',context+' failed in the tool window. Review the current draft and worker status before retrying.')
      throw error
    }finally{
      diagnostic('PERF',context+' · UI dispatch',Math.round((performance.now()-started)*10)/10)
    }
  }
  function btn(label,fn,...options){
    const action=/^(Refresh|Search|Send|Cancel|Back|Revert|Insert command|Server Manager|Config Editor|Review in Server Manager|Open authorization link|Commands|Vehicles|Modded|Items|Install|Updates|Verify|Mods|Live output)$/.test(label)
      ?label:'Select tool action'
    return ui.btn(label,event=>localAction(action,()=>fn(event)),...options)
  }
  const app=detail=>body.dispatchEvent(new CustomEvent('open-app',{detail}))
  const link=label=>btn(label,()=>app(label))
  const active=()=>p.online&&!serverLocked(p)&&(!lan||lan.overview?.online===true)
  const identity=()=>[p.prefix,p.pid,p.started,p.setup.revision].join(':')
  body.classList.add('gt','gt-native')
  // Requests outlive minimized windows. A reopened window owns the shared draft.
  s.paint=draw
  s.notice=(message,failed,action)=>{
    note(message,failed)
    if(!lan&&name==='Hytale Manager')hyResult(action,message,failed).catch(()=>diagnostic('ERROR','Hytale result dialog unavailable. Check Live output.'))
  }
  // The existing job owns its feedback even if another window mounts the draft.
  // Never copy paths, approval links, codes, provider replies or exceptions here.
  s.showWork=()=>{
    if(!window.eccFeedback||lan?.live&&!lan.live())return
    try{
      window.eccFeedback(body,s.work?.view||null)
      if(s.work&&s.busy&&!s.working&&body.inert){
        // Keep status and progress exposed to assistive technology during writes.
        for(const child of body.children)if(child!==status&&!child.classList.contains('ecc-feedback'))child.inert=true
        body.inert=false
      }
    }catch{
      diagnostic('ERROR','Tool progress could not be displayed. Check Operations before retrying.')
    }
  }
  function stage(state,reason,values){
    if(!s.work||!s.busy)return
    const {started,title}=s.work.view
    s.work.view={state,reason,started,title,...values}
    s.showWork?.()
  }
  function measured(label){
    const match=/^(Staging bytes|Preparing files|Downloading files|Downloader progress) (\d{1,19})\/(\d{1,19})$/.exec(label)
    if(!match)return false
    const done=Number(match[2]),total=Number(match[3])
    if(!Number.isSafeInteger(total)||!Number.isSafeInteger(done)||total<=0||done>total||
        (match[1]==='Downloader progress'&&total!==100))return false
    stage('progress',match[1],{done,total,unit:match[1]==='Staging bytes'?'bytes':match[1]==='Downloader progress'?'%':'files'})
    return true
  }
  function outcome(state,reason){
    if(s.work)s.work.outcome={state,reason}
  }
  const fileRun=(action,task,operation)=>run(action,task,{operation})
  // Retain the primary worker's ID even when cancellation or partial success
  // arrives as a normal reply. History and inventory reads have their own IDs.
  async function fileRequest(params,progress,files){
    const work=s.work,prefix=p.prefix
    const reply=await window.toolRequest('game',p,params,progress,files)
    if(work&&s.work===work&&work.operation&&Number.isSafeInteger(reply?.requestId)&&reply.requestId>0)
      work.journal='Game tools · '+work.operation+' for ['+prefix+'] · request '+reply.requestId
    return reply
  }
  async function run(action,task,file){
    if(s.busy)return
    const started=performance.now()
    s.busy=true
    body.inert=true
    const work=s.work=file?{operation:file.operation,view:{started,title:action.replace(/([a-z])([A-Z])/g,'$1 $2'),state:'pending',
      reason:lan?'Waiting for the host to confirm this request.':'Waiting for the game tool to report its next step.'}}:null
    diagnostic('DEBUG',name+' · '+action+' requested')
    note(action+'…')
    s.showWork?.()
    let message,failed=false
    try{
      message=await task()
      diagnostic('CONTEXT',name+' · '+action+' '+(work?.outcome?.state||'completed'))
    }catch(e){
      failed=true
      message=e.message||'The request did not complete. Check Live Logs.'
      if(work){
        work.journal??=e.journal
        if(!work.outcome){
          if(/profile (?:or process )?changed|inventory changed|stale|revision changed/i.test(message))
            outcome('stale','The profile or inventory changed. Refresh before reviewing these files again.')
          else if(/cancel|interrupt|time[ -]?out|timed out|disconnect|connection lost/i.test(message))
            outcome('interrupted','The final state is unknown. Check current files and operation history before retrying.')
          else outcome('failed','Review the tool message and current files before retrying.')
        }
      }
      if(action==='Send command')reportCommand(message,performance.now()-started)
      diagnostic('CONTEXT',name+' · '+action+' did not complete. The tool will refresh its status.')
      diagnostic('ERROR',name+' · '+action+' failed. Review the local tool status before retrying.')
      log(name+' · '+action+' failed. '+message,'ERROR')
    }finally{
      if(work){
        const result=work.outcome||{state:'complete',reason:'The tool finished this request.'}
        work.view={started,title:work.view.title,...result,journal:['failed','partial','interrupted','stale'].includes(result.state)?work.journal:undefined}
      }
      s.busy=false
      // A profile switch detaches retained windows. The LAN guard suppresses
      // stale replies and skips paintTool, so release this request's lock here.
      if(lan&&!body.isConnected)body.inert=false
      diagnostic('PERF',name+' · '+action+' round trip',Math.round(performance.now()-started))
      s.paint?.()
      if(message)s.notice?.(message,failed,action)
    }
  }
  function confirm(text,yes,proceed){
    const expected=identity()
    const cancel=btn('Cancel',draw)
    body.replaceChildren(group('gt-alert gt-prompt',el('div','',text),cancel,btn(yes,()=>{
      if(identity()!==expected){draw();return note('The profile or process changed. Review the action again.',true)}
      proceed()
    },'primary')),status)
    cancel.focus()
  }
  function tabs(options,icons){
    if(commandApps[name]||name==='Hytale Mods'){s.tab=commandApps[name]||'Mods';return}
    if(!options.includes(s.tab))s.tab=options[0]
    body.append(group(icons?'gt-tabs gt-hy-nav':'gt-tabs',...options.map(tab=>btn(tab,()=>{
      if(s.tab===tab)return
      s.tab=tab;s.offset=0;s.filter='';s.selected=null
      draw()
    },tab===s.tab?'on':'',true,icons?.[tab]))))
  }
  async function server(action,payload={}){
    if(!active()||!profiles.includes(p)||lan?.live&&!lan.live())throw Error('Start this server and wait for Server Control to finish.')
    const expected=identity()
    let reply
    try{
      if(lan){
        if(action==='players'&&lan.players)return await lan.request('players')
        if(action==='Transport'&&lan.owner&&lan.overview.protocols.includes(payload.protocol)){
          const result=await lan.request('check',{protocol:payload.protocol})
          return {...result,message:'Check returned'}
        }
        if(action==='send'&&lan.overview.enabled&&(payload.mode==='command'?lan.commands:lan.chat)){
          return await lan.request(payload.mode,{text:payload.text,confirmed:true})
        }
        throw Error('This action is unavailable for this account.')
      }
      reply=await window.serverRequest(action,p,payload)
    }
    finally{
      if(expected!==identity()||!p.online||!profiles.includes(p))throw Error('Stale response ignored. The server changed. Check Live Logs before retrying.')
    }
    const row=reply?.servers?.find(x=>x.prefix===p.prefix)
    if(row&&(!row.online||row.pid!==p.pid||row.started!==p.started))
      throw Error('Stale response ignored. The server changed. Check Live Logs before retrying.')
    return reply?.result
  }
  // Share one confirmed roster per server. Spawners still own their individual selections.
  const rosterState=p.tools
  function roster(){
    if(rosterState.roster?.session!==identity()||performance.now()>=rosterState.roster.until)return []
    return rosterState.roster.players
  }
  function refreshPlayers(){
    run('Refresh players',async()=>{
      const ticket=rosterState.roster={}
      const expected=identity()
      for(let i=0;i<4;i++){
        if(i)await new Promise(resolve=>setTimeout(resolve,1000))
        if(expected!==identity()||ticket!==rosterState.roster)throw Error('The server or player list changed during refresh.')
        const result=await server('players')
        if(ticket!==rosterState.roster)return 'A newer player refresh replaced this request.'
        if(result.pending&&i<3)continue
        if(result.pending)throw Error(result.note||'Still waiting for a player list. Refresh again.')
        const players=result.players.filter(player=>typeof player==='string'&&player.trim())
        rosterState.roster={players,session:expected,received:Date.now(),until:performance.now()+30000,
          observed:result.observed||[],ids:new Map((result.playerIds||[]).map(x=>[x.name,x.id]))}
        if(!state.manual&&!players.includes(state.target))delete state.target
        for(const other of ['Players','Server Commands',...Object.keys(commandApps)])
          if(other!==name&&!rosterState[other]?.busy&&other!=='Connection Checks')rosterState[other]?.paint?.()
        return result.note||players.length+' players online.'
      }
    })
  }
  function players(){
    const count=p.nav?.dataset.currentPlayers??'—'
    const heading=rosterState.playerHeading=el('strong','gt-grow','Online players · '+count)
    heading.dataset.currentPlayers=count
    s.body=body
    rosterState.playerPanel=s
    body.append(row(heading,btn('Refresh players',refreshPlayers,'',active(),'refresh')))
    const list=rosterState.roster
    const recent=list?.session===identity()&&performance.now()<list.until
    if(recent&&list.observed.length)body.append(read('Recent joins · unconfirmed',list.observed.join(', ')))
    if(!roster().length)return body.append(el('p','gt-talk',!(lan?lan.overview?.online:p.online)?'Server offline.':recent?'No confirmed players returned.':'Refresh to query this server.'))
    for(const player of roster())body.append(row(el('span','gt-grow gt-read',player+(list.ids.has(player)?' · ID '+list.ids.get(player):'')),(!lan||lan.commands)&&btn(state.target===player?'Targeted':'Target',()=>{
      if(list!==rosterState.roster||!roster().includes(player))return note('Refresh the player list first.',true)
      state.target=player
      state.manual=false
      app('Server Commands')
      if(!state['Server Commands']?.busy)state['Server Commands']?.paint?.()
      draw()
    },state.target===player?'on':'')))
  }
  function composer(){
    const chat=lan?.app==='chat'||s.chat===true
    const draft=chat?'chatDraft':'draft'
    const available=()=>active()&&(!lan||lan.overview?.enabled)
    const line=input(chat?'Message to players':'Command to send',s[draft]||'')
    line.className='gt-command-line'
    line.maxLength=2048
    const send=btn(chat?'Review chat':'Send',submit,'primary gt-command-send',available()&&!!line.value.trim(),'send')
    function submit(){
      const text=line.value.trim()
      if(!available())return note('Server unavailable. Your draft is retained.',true)
      if(!text||text.length>2048||/[\x00-\x1f\x7f]/.test(text))return note('Enter one command of up to 2,048 characters.',true)
      const recipient=!chat&&s.recipient
      const validTarget=()=>!recipient||recipient.session===identity()&&(recipient.manual?
        recipient.name===state.manual:!state.manual&&recipient.name===state.target&&
        roster().includes(recipient.name)&&recipient.id===rosterState.roster.ids.get(recipient.name))
      if(!validTarget())return note('Refresh the target player and insert the command again.',true)
      if(!chat&&/\{(?:player|user|quantity)\}|<(?:player|username)>/i.test(text))return note('Replace the remaining placeholders before sending.',true)
      const route=s.route||'Auto'
      confirm('Send to '+p.profile+' ['+p.prefix+']'+(lan?'':' · PID '+p.pid)+' · '+route+'?\n'+text,'Send',()=>run(chat?'Send chat':'Send command',async()=>{
        if(!validTarget())throw Error('Refresh the target player and insert the command again.')
        if(s[draft]?.trim()!==text||s.paint!==draw)throw Error('The draft changed. Review it again.')
        const result=await server('send',{mode:chat?'chat':'command',text,route,verbose:!!s.verbose})
        if(result?.outcome!=='adapter_returned'||!lan&&!result.route)throw Error('Missing command result. Delivery uncertain. Check server output before retrying.')
        if(s[draft]?.trim()===text){s[draft]='';if(!chat)s.recipient=null}
        const message=(result.route||'Server')+' adapter returned. Check server output for execution.'
        log(name+' · '+message)
        reportCommand(message+(result.reply?' · '+result.reply:''),result.elapsedMs,result.detail)
        return message+(result.reply?' · '+result.reply:'')
      }))
    }
    line.oninput=()=>{s[draft]=line.value;if(!chat)s.recipient=null;send.disabled=!available()||!line.value.trim()}
    line.onpaste=e=>{if(/[\r\n]/.test(e.clipboardData?.getData('text/plain'))){e.preventDefault();note('Paste one line at a time.',true)}}
    line.onkeydown=e=>{if(e.key==='Enter'&&!e.repeat&&!e.isComposing)localAction('Send',submit)}
    body.append(row(line,send))
    if(name!=='Server Commands'&&!commandApps[name])return
    const verbose=input('Verbose debug','','checkbox')
    verbose.checked=!!s.verbose
    verbose.onchange=()=>{s.verbose=verbose.checked;diagnostic('DEBUG','Changed command and connection diagnostics');draw()}
    const options=row(field('Verbose debug',verbose),btn('Clear output',()=>{s.output=[];draw()}))
    if(!lan&&['pw','sf'].includes(p.id)){
      const route=select('Command route',['Auto',p.id==='sf'?'API':'REST'],s.route||'Auto')
      route.onchange=()=>{s.route=route.value}
      options.prepend(route)
    }
    body.append(options,el('pre','gt-code gt-log',(s.output||[]).map(x=>x.text+(s.verbose?x.detail:'')).join('\n')||'Command output'))
  }
  function reportCommand(text,ms,workerDetail){
    const detail=' · '+p.prefix+' · '+(s.route||'Auto')+(Number.isFinite(ms)?' · '+Math.round(ms)+' ms':'')+(workerDetail?' · '+workerDetail:'')
    ;(s.output??=[]).unshift({text:String(text).slice(0,4096),detail})
    s.output.length=Math.min(s.output.length,40)
  }
  function transportChecks(){
    const route=lan?lan.overview.protocols.find(x=>!['PID','STDIN'].includes(x))||'Automatic':p.setup.protocol
    const selected=route==='HTTPS API'?'API':route
    const session=identity()
    if(s.checkSession!==session){
      s.checkSession=session
      s.checks=new Map()
    }
    body.append(grid(read('Server',p.prefix),!lan&&read('Managed PID',active()?p.pid:'Unavailable'),
      read('Command route',route||'Disabled')),
      el('p','gt-talk','Checks use the running server and its saved connection. Review each result before retrying.'))
    const list=group('gt-grid')
    for(const protocol of ['PID','STDIN','RCON','Telnet','API','REST']){
      const available=lan?lan.owner&&lan.overview.protocols.includes(protocol):protocol==='PID'||protocol==='STDIN'||protocol===selected
      const check=()=>run('Check '+protocol,async()=>{
        s.checks.delete(protocol)
        if(session!==identity())throw Error('Server changed. Refresh the checks first.')
        const result=await server('Transport',{protocol,verbose:!!s.verbose})
        if(result?.protocol!==protocol||!result.message)throw Error('No matching check result was received.')
        s.checks.set(protocol,result.message+' · '+Math.round(result.elapsedMs)+' ms')
        return result.message
      })
      list.append(group('gt-read',btn('Check '+protocol,check,'',available&&active()),
        el('small','',!available?'Not configured':!active()?'Waiting for server':s.checks.get(protocol)||'Not checked')))
    }
    body.append(list)
    if(name!=='Server Manager'&&!body.closest('[data-lan-checks]'))body.append(link('Server Manager'))
  }
  const catalogKey=()=>JSON.stringify([p.setup.revision,s.tab,s.filter,s.offset,s.ini,s.extra,s.build,s.modKind])
  function invalidateCatalog(){
    s.loading=null;s.entries=[];s.total=0;s.selected=null;s.info='';s.details=null
  }
  async function loadCatalog(recallId){
    const key=catalogKey()
    invalidateCatalog()
    const ticket=s.loading={}
    s.loaded=key
    const start=performance.now()
    diagnostic('DEBUG','Reading the selected catalog page.')
    draw()
    try{
      const args={tab:s.tab,search:s.filter||'',offset:s.offset||0}
      const result=lan?await lan.request('catalog',args):(await window.toolRequest('catalog',p,{...args,
        ...(s.tab==='Modded'?{ini:s.ini,build:s.build,extra:s.extra,modKind:s.modKind||'Item'}:{})})).result
      if(ticket!==s.loading||key!==catalogKey())return
      s.entries=result.entries;s.total=result.total;s.info=result.note
      if(typeof recallId==='string'){
        s.selected=s.entries.find(item=>item.id===recallId)||null
        if(!s.selected)s.info='That saved selection was not found. Check the current catalog or mod settings.'
      }
      if(s.tab==='Modded'){
        s.details=result.details
        s.iniFiles=result.iniFiles
      }
      diagnostic('CONTEXT','Loaded '+result.entries.length+' catalog entries for the current page.')
    }catch(e){
      if(ticket!==s.loading)return
      s.info=e.message||'Catalog unavailable. Retry the scan.'
      diagnostic('ERROR','Catalog load failed. Review the profile and local files.')
    }finally{
      diagnostic('PERF','Catalog worker round trip',performance.now()-start)
      if(s.loading===ticket){
        s.loading=null
        if(s.paint===draw&&body.isConnected)draw()
        else if(s.paint!==draw)s.paint?.()
      }
    }
  }
  function modSettings(){
    const ini=input('Server INI',s.ini??s.details?.ini??'')
    const extra=input('Additional mods folder',s.extra||'')
    const build=input('Server build',s.build??'42.0')
    const kind=select('Mod type',['Item','Vehicle'],s.modKind||'Item')
    const discovered=select('Detected INIs',s.iniFiles||[],ini.value)
    const settings=group('gt-grid',field('Build',build),field('Show',kind))
    const invalidate=()=>{
      s.ini=ini.value.trim();s.extra=extra.value.trim();s.build=build.value.trim();s.modKind=kind.value;s.offset=0
      invalidateCatalog()
      s.loaded=catalogKey()
      for(const node of body.querySelectorAll('.gt-choices,.gt-insert,.gt-details'))node.remove()
      note('Inputs changed. Scan to refresh the catalog.')
    }
    for(const node of [ini,extra,build,kind])node.oninput=invalidate
    const browse=(ctrl,file=false)=>btn('Browse',e=>window.browseProfileFolder(e.currentTarget,ctrl,msg=>note(msg,true),file))
    if(discovered.options.length){
      discovered.prepend(new Option('Select server INI',''))
      discovered.value=ini.value
      discovered.onchange=()=>{ini.value=discovered.value;invalidate()}
      body.append(discovered)
    }
    body.append(row(ini,browse(ini,true)),row(extra,browse(extra)),settings,
      row(btn('Scan mods',()=>{invalidate();loadCatalog()}),btn('Scan details',()=>{
        if(!s.details)return note('Run a scan first.',true)
        const d=s.details
        const lines=['Server INI · '+d.ini,'Build · '+d.build,'Enabled · '+d.enabled+'   Found · '+d.found+'   Scripts · '+d.files,
          'Missing · '+(d.missing.join(', ')||'None'),'Searched folders',...d.roots,...d.warnings]
        if(s.selected)lines.push('Selected · '+s.selected.id,s.selected.mod,s.selected.script,s.selected.conflicts)
        const text=lines.filter(Boolean).join('\n')
        body.replaceChildren(el('pre','gt-code gt-log',text),row(btn('Copy all',async()=>{
          try{await navigator.clipboard.writeText(text);note('Scan details copied.')}catch{note('Clipboard unavailable. Select the text to copy.',true)}
        }),btn('Close',draw)),status)
      },'gt-details',!!s.details)))
  }
  function commands(){
    s.tab=commandApps[name]||'Commands'
    if(s.loaded!==catalogKey())invalidateCatalog()
    if(s.tab==='Checks')return transportChecks()
    if(lan&&!lan.overview.tabs.includes(s.tab))return body.append(el('p','gt-talk','This catalog is unavailable for this profile.'))
    if(!lan&&['mc','hy','pz'].includes(p.id)&&window.gameImages)body.append(window.gameImages.panel(p,s,()=>{if(s.tab!=='Checks')loadCatalog()}))
    if(!lan&&s.tab==='Modded'){
      const scan=el('details','gt-scan')
      const summary=el('summary','','Mod sources · '+(s.modKind||'Item')+' · Build '+(s.build||'42.0'))
      scan.append(summary);scan.open=s.scanOpen??!s.entries?.length
      scan.ontoggle=()=>{if(scan.isConnected)s.scanOpen=scan.open}
      body.append(scan)
      modSettings()
      while(scan.nextSibling)scan.append(scan.nextSibling)
    }
    if(s.loading){
      body.append(row(el('span','gt-talk','Loading catalog…'),btn('Cancel',()=>{
        invalidateCatalog();s.info='Catalog request dismissed. Search again to retry.';draw()
      })))
      return
    }
    const search=input('Search '+s.tab.toLowerCase(),s.filter||'','search')
    search.maxLength=lan?96:128
    const filter=()=>{s.filter=search.value.trim();s.offset=0;loadCatalog()}
    search.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing&&!e.repeat)localAction('Search',filter)}
    const offset=s.offset||0,total=s.total||0
    const page=n=>{s.offset=offset+n;loadCatalog()}
    body.append(row(search,btn('Search',filter),btn('‹',()=>page(-60),'',offset>0),
      el('small','gt-talk',total?(offset+1)+'–'+Math.min(total,offset+60)+' of '+total:'0 results'),
      btn('›',()=>page(60),'',offset+60<total)))
    const choices=group('gt-grid gt-choices')
    const spawn=s.tab!=='Commands'
    choices.classList.add(spawn?'gt-inventory':'gt-actions')
    if(s.tab==='Vehicles'||s.tab==='Modded'&&s.modKind==='Vehicle')choices.classList.add('gt-garage')
    const shelf=gameCatalogShelf(p,s,()=>s.selected?.id,id=>localAction('Recall selection',()=>{
      s.filter=id;s.offset=0;loadCatalog(id)
    }),{el,group,btn})
    if(spawn&&s.entries?.length){
      const count=s.entries.filter(item=>window.gameImages?.hasArtwork(item)).length
      if(count<s.entries.length)body.append(el('small','gt-talk',count+' of '+s.entries.length+' previews on this page'+(lan?'':' · Open Game Images above to repair missing artwork.')))
    }
    const preview=el('code','gt-code gt-grow')
    const insert=btn('Insert command',()=>{
      if(!command())return
      s.draft=command()
      const player=state.manual||state.target
      const targeted=spawn||/\{(?:player|user)\}|<(?:player|username)>/i.test(s.selected.command)
      s.recipient=targeted&&player?{name:player,manual:!!state.manual,session:identity(),
        id:state.manual?null:rosterState.roster?.ids?.get(player)}:null
      draw()
      body.querySelector('.gt-command-line')?.focus()
    })
    const qty=input('Quantity',s.qty||'1','number')
    qty.className='gt-qty';qty.min=1;qty.max=99
    qty.oninput=()=>{s.qty=qty.value;show()}
    function command(){
      const template=s.selected?.command
      if(!template)return ''
      const target=state.manual||state.target
      const valid=target&&(state.manual||roster().includes(target))&&!/["\\\x00-\x1f;{}]/.test(target)
      if(!spawn)return valid?template.replace(/"?(?:\{(?:player|user)\}|<(?:player|username)>)"?/gi,m=>
        m.includes('"')||/\s/.test(target)?'"'+target+'"':target):template
      if(!valid||(p.id!=='pz'&&/\s/.test(target)))return ''
      if(template.includes('{quantity}')&&(!qty.value||!qty.validity.valid))return ''
      return template.replaceAll('{quantity}',qty.value).replaceAll('{player}',()=>target)
    }
    const details=read(spawn?'Selection':'Command details','')
    details.classList.add('gt-details')
    function show(){
      if(spawn)details.lastChild.textContent=s.selected?[s.selected.label,s.selected.id,s.selected.source].filter(Boolean).join(' · '):'Select an entry to prepare a command.'
      shelf.refresh()
      if(!spawn)details.lastChild.textContent=s.selected?.tooltip||s.selected?.source||'Select a command to review its syntax.'
      preview.textContent=command()||(s.selected?'Choose or enter a valid target and quantity.':'Choose a catalog entry.')
      insert.disabled=!command()
    }
    for(const item of s.entries||[]){
      const category=String(item.source||'')
      const symbol=/Players?|Whitelist|Moderation/i.test(category)?'people':/World/i.test(category)?'globe':
        /Server|Admin|Permissions|Builder/i.test(category)?'wrench':/Debug/i.test(category)?'search':'terminal'
      const pick=btn(item.label,()=>{
        s.selected=item
        shelf.remember()
        for(const b of choices.children)b.classList.toggle('on',b===pick)
        if(s.tab==='Modded')qty.hidden=qtyLabel.hidden=item.kind==='Vehicle'
        show()
      },s.selected===item?'on':'',true,item.kind==='Vehicle'?'car':spawn?'pack':symbol)
      pick.dataset.tip=[item.label,item.source,item.command,item.tooltip,item.script].filter(Boolean).join(' · ')
      pick.append(el('small','gt-talk',[spawn?item.id:'',item.source].filter(Boolean).join(' · ')))
      if(spawn)window.gameImages?.icon(pick,item)
      pick.ondblclick=()=>{if(!insert.disabled)insert.click()}
      pick.onkeydown=e=>{
        if(e.key==='Enter'&&!e.repeat&&!e.isComposing){e.preventDefault();pick.click();if(!insert.disabled)insert.click()}
      }
      choices.append(pick)
    }
    const sources=[...new Set((s.entries||[]).map(item=>item.source).filter(Boolean))]
    if(sources.length){
      const mod=s.tab==='Modded'
      const source=select(mod?'Mod on this page':'Category on this page',[mod?'All mods':'All categories',...sources])
      source.onchange=()=>localAction('Filter page',()=>{
        for(const [i,card] of Array.from(choices.children).entries()){
          card.hidden=!!source.selectedIndex&&s.entries[i].source!==source.value
          if(card.hidden&&s.selected===s.entries[i]){
            s.selected=null
            card.classList.remove('on')
            if(mod)qty.hidden=qtyLabel.hidden=s.modKind==='Vehicle'
          }
        }
        show()
      })
      shelf.node.prepend(source)
    }
    choices.classList.add('gt-cards')
    body.append(shelf.node,choices,details)
    if(!choices.children.length||s.info)body.append(el('small','gt-talk',s.info||'No matches. Try a different search.'))
    const qtyLabel=el('span','','Qty')
    {
      const target=select('Online player',roster(),state.target)
      target.prepend(new Option(roster().length?'Choose a player':'Refresh online players',''))
      target.value=state.target||''
      const manual=input('Manual player or ID',state.manual||'')
      manual.maxLength=96
      manual.oninput=()=>{state.manual=manual.value.trim();state.target='';target.value='';show()}
      target.onchange=()=>localAction('Select online target',()=>{state.manual=manual.value='';state.target=target.value;show()})
      qty.hidden=qtyLabel.hidden=!spawn||s.tab==='Vehicles'||s.selected?.kind==='Vehicle'
      const canList=!lan||lan.players
      const targets=row(canList&&target,canList&&btn('Refresh',refreshPlayers,'',active(),'refresh'),manual,qtyLabel,qty)
      targets.classList.add('gt-targets')
      body.append(targets)
    }
    show()
    body.append(group('gt-row gt-insert',preview,insert))
    composer()
    if(!s.busy&&s.loaded!==catalogKey())queueMicrotask(()=>{if(body.isConnected&&s.paint===draw&&!s.busy&&s.loaded!==catalogKey())loadCatalog()})
  }

  function launchEditor(){
    if(lan&&p.id==='pw'){
      body.append(read('Server executable','Managed on the server PC'),
        read('Launch arguments','Managed on the server PC'),row(link('Server Manager'),link('Config Editor')))
      return
    }
    const java=p.id==='mc',saved=lan?lan.launcher.settings:p.setup
    const exe=input('Server launcher',saved.executable)
    const args=input('Launch arguments',saved.argsHidden?'':saved.args)
    const preview=el('code','gt-code')
    if(!lan)body.append(field(java?'Server JAR or launcher':'Server executable',exe))
    const patch={}
    const controls=[]
    function number(key,label,value,max,optional=false){
      const i=input(label,value??'','number')
      i.min=1;i.max=max;i.required=!optional
      if(lan)i.disabled=!lan.launcher.editable
      body.append(field(label,i))
      controls.push({i,key,value})
    }
    if(java){
      if(Object.hasOwn(saved,'minRam'))number('minRam','Initial RAM (GiB)',saved.minRam,512,true)
      number('ram','Maximum RAM (GiB)',saved.ram,512,true)
    }else{
      number('port','Server port',saved.port,65535)
      if(['REST','RCON'].includes(saved.protocol))number('remote',saved.protocol+' port',saved.remote,65535)
    }
    if(!lan){
      body.append(field(saved.argsHidden?'Replacement arguments':'Launch arguments',args))
      window.launchReference?.(p.id,body)
    }
    const hint=el('p','gt-talk')
    function update(){
      for(const k of Object.keys(patch))delete patch[k]
      for(const {i,key,value} of controls){
        if(i.value!==String(value??''))patch[key]=i.value===''?'':+i.value
      }
      if(lan){
        const min=patch.minRam??saved.minRam,max=patch.ram??saved.ram
        preview.textContent=[min&&'-Xms'+min+'G',max&&'-Xmx'+max+'G'].filter(Boolean).join(' ')||'Java defaults'
        hint.textContent=lan.launcher.editable?'Review memory changes in Server Manager.':'Memory settings are read-only.'
        return
      }
      if(exe.value.trim()!==saved.executable)patch.executable=exe.value.trim()
      if(args.value!==saved.args&&(!saved.argsHidden||args.value.trim()))patch.args=args.value
      const jar=java&&/\.jar$/i.test(exe.value.trim())
      const argText=saved.argsHidden&&!args.value?'[stored arguments hidden]':args.value
      const min=patch.minRam??saved.minRam,max=patch.ram??saved.ram
      preview.textContent=(jar?'java '+(min?'-Xms'+min+'G ':'')+(max?'-Xmx'+max+'G ':'')+'-jar ':'')+'"'+exe.value.trim()+'" '+argText
      hint.textContent=(saved.argsHidden?'Leave arguments blank to keep the stored value. ':'')+(java?(jar?'ECC applies memory settings when launching the JAR.':'For a script or Java executable, check memory options in its own arguments.'):
        'Check launch flags against your server settings. Editing the profile does not change game files.')
    }
    for(const control of [exe,args,...controls.map(c=>c.i)])control.oninput=update
    update()
    body.append(preview,hint,row(btn('Revert',draw),btn('Review in Server Manager',()=>{
      update()
      if(!lan&&saved.revision!==p.setup.revision)return note('Profile changed. Revert to refresh the saved values.',true)
      if(!lan&&!exe.value.trim()||controls.some(c=>!c.i.validity.valid))return note('Check the launcher and number fields.',true)
      const min=patch.minRam??saved.minRam,max=patch.ram??saved.ram
      if(java&&max&&min&&+max<+min)return note('Maximum RAM must cover the initial RAM.',true)
      if(!java&&(patch.port??saved.port)===(patch.remote??saved.remote))return note('Use distinct game and command ports.',true)
      if(!Object.keys(patch).length)return app('Server Manager')
      if(lan){
        if(lan.launcher.editable&&lan.reviewHeap({...patch})===true)app('Server Manager')
        return
      }
      if(!stageLaunchOptions(p,patch))return note('Resolve overlapping drafts in your profile editors first.',true)
      diagnostic('CONTEXT',name+' · Launcher changes staged for review')
      note('Review and save the draft in Server Manager.')
      app('Server Manager')
    },'primary',!lan||lan.launcher.editable),link('Config Editor')))
  }
  const stopped=()=>!p.online&&!serverLocked(p)&&!p.editor?.saving
  function hyOperation(status,stage){
    // A failed list refresh must never change or replay the worker request.
    try{window.eccOperations?.hytale?.(p.prefix,s.working,status,stage)}
    catch{diagnostic('ERROR','Hytale operation display unavailable. Check Live output.')}
  }
  function hyHistory(message){
    s.history??=[]
    s.history.unshift(message)
    s.history.length=Math.min(100,s.history.length)
  }
  async function hyResult(action,message,failed){
    // A background operation still owns its history, never the foreground dialog.
    if(!body.isConnected||!body.getClientRects().length||document.querySelector('dialog[open]'))return
    const title=({Files:'File verification',DownloaderAuthStatus:'Saved download login',DownloaderVersion:'Downloader version',
      DownloaderCheck:'Downloader update check',ServerCheck:'Server update check',DownloaderUpdate:'Downloader installation',
      ServerUpdate:'Server installation',DownloaderReauthorize:'Download login'})[action]
    if(!title||!window.eccPatch)return
    const info=s.data?.hytale
    const warning=failed||action==='Files'&&!info?.all||action==='DownloaderAuthStatus'&&!info?.login||
      /unavailable|installed version is unknown/i.test(message)
    const next=failed&&info?.downloader?'Live output':warning?'Install':action==='ServerUpdate'?'Server Control':
      action==='Files'?'Updates':'Verify'
    const result=await window.eccPatch.ask({title:title+' · '+p.profile,message,
      tone:warning?'warning':'info',choices:[{value:'cancel',label:'Close'},{value:'next',label:next}]})
    if(result!=='next'||s.paint!==draw||s.busy||!body.isConnected)return
    localAction('Review result',()=>{
      if(next==='Server Control')return app(next)
      s.tab=next
      draw()
    })
  }
  function openDownloader(auth){
    if(!auth||s.auth!==auth||!s.job||s.cancelJob===s.job)return
    try{window.openDeviceLink(auth.url)}
    catch{note('Browser unavailable. Copy the URL and open it in your browser.',true)}
  }
  function authPanel(){
    const auth=s.auth
    body.replaceChildren(el('h3','',p.profile+' · '+(auth?'Downloader approval':s.working)),
      el('p','gt-talk',auth?'Approve the downloader in your browser. ECC will continue automatically. Server startup uses a separate code.':s.stage))
    if(auth){
      const copy=async(value,label)=>{
        if(s.auth!==auth)return
        try{await navigator.clipboard.writeText(value);if(s.auth===auth)note(label+' copied.')}
        catch{if(s.auth===auth)note('Select the '+label+' above and press Ctrl+C.',true)}
      }
      const prompt=group('gt-hy-card gt-hy-auth',el('strong','','Waiting for downloader approval'),
        el('code','gt-code gt-hy-code',auth.code),el('code','gt-code',auth.url),
        row(btn('Reopen in default browser',()=>openDownloader(auth),'primary'),
          btn('Copy code',()=>copy(auth.code,'Code')),btn('Copy URL',()=>copy(auth.url,'URL'))))
      prompt.setAttribute('role','dialog')
      prompt.setAttribute('aria-label','Hytale downloader approval')
      body.append(prompt)
    }
    if(s.job&&s.cancelJob!==s.job&&['DownloaderVersion','DownloaderCheck','ServerCheck','DownloaderUpdate','ServerUpdate','DownloaderReauthorize','Search','CheckMods','UpdateMod'].includes(s.working))body.append(btn(auth?'Cancel Download Login':'Cancel operation',()=>{
      s.cancelJob=s.job
      window.chrome.webview.postMessage({type:'tools.cancel',job:s.job})
      hyOperation('Progress','Cancellation requested')
      s.auth=null;s.stage='Cancellation requested. Waiting for the worker to finish.';stage('pending',s.stage);hyHistory(s.stage);s.paint?.()
    }))
    if(s.history?.length)body.append(el('strong','gt-read','Live output'),el('pre','gt-code gt-log',s.history.join('\n')))
    body.append(status)
    body.inert=false
  }
  function game(operation='Inspect',params={},files){
    if(lan){
      if(!lan.owner)return
      if(operation==='Inspect'){
        s.inspected=p.setup.revision
        return fileRun('Read server files',async()=>{
          s.data=await lan.request('inspect')
        })
      }
      const action=params.op
      if(operation!=='Hytale'||!['Files','DownloaderCheck','DownloaderVersion','ServerCheck','CheckMods'].includes(action))return
      return fileRun('Hytale · '+action,async()=>{
        const confirmed=action==='CheckMods'
        if(confirmed){
          stage('waiting','Review the request before saving mod metadata.')
          if(!await lan.review('Check linked projects and save updated CurseForge metadata?'))return outcome('interrupted','Review cancelled. No request was sent.')
          stage('pending','Waiting for the host to check linked projects.')
        }
        const result=await lan.request('hytale',{action,confirmed})
        return result.facts.join('\n')
      })
    }
    const before=identity()
    const launch={p,pid:p.pid,started:p.started,gameIdentity:p.gameIdentity,revision:p.setup.revision}
    let stoppedForUpdate=false,updated=false
    if(params.op==='ServerUpdate')delete s.restartSession
    const inspect=operation==='Inspect'
    const expected=p.setup.revision
    if(inspect)s.inspected=expected
    let jobStatus='Completed'
    return fileRun(inspect?'Read server files':params.op||'Save preference',async()=>{
      try{
        if(!inspect&&!(operation==='PzMod'&&['Workshop','Details'].includes(params.op))&&!['Files','DownloaderAuthStatus','Conflicts','Folder','ModFolder','Configs','OpenSelected','Search','MoreMods','ModPage'].includes(params.op)&&!stopped()&&
          !(params.op==='ServerUpdate'&&params.stageRunning&&active()))throw Error('Stop the server before changing its files.')
        if(p.id==='hy'){
          s.working=params.op||'Inspect'
          s.stage=({Search:'Searching Hytale projects',Link:'Verifying the selected project',CheckMods:'Checking linked mods',UpdateMod:'Verifying the current release and download'})[params.op]||'Checking files · status unknown while pending'
          if(!inspect)params.job=s.job=crypto.randomUUID()
          if(!inspect){hyOperation('Running');hyHistory('Started · '+s.working.replace(/([a-z])([A-Z])/g,'$1 $2'))}
          s.paint?.()
        }
        const downloader=p.id==='hy'&&/^(Downloader|Server)(Check|Version|Update|Reauthorize)$/.test(params.op)
        const prompted=new Set()
        if(downloader)log('Hytale · Started '+params.op.replace(/([a-z])([A-Z])/g,'$1 $2'))
        const {result}=await fileRequest({operation,...params},async progress=>{
          if(s.job&&s.cancelJob===s.job)return
          if(params.job&&params.job!==s.job)return
          if(progress?.url){
            // Only the host's validated, matching device pair reaches this channel.
            if(!downloader||!s.job||prompted.has(progress.code))return
            prompted.add(progress.code)
            s.auth=progress
            stage('waiting','Approve downloader access in your browser or cancel the login here.')
            hyOperation('Progress','Waiting for approval')
            hyHistory('Waiting for downloader approval')
            log('Hytale · Waiting for downloader approval. Open Hytale Manager to view the code.')
            s.paint?.()
            openDownloader(progress)
          }
          if(progress?.stage){
            if(/^Downloader login confirmed(?: |$)/.test(progress.stage))s.auth=null
            if(!s.auth&&!measured(progress.stage))stage('progress',
              progress.stage==='Package staged. Waiting for managed shutdown'?'Waiting for managed shutdown before installation.':
              downloader?'The downloader is running. See Live output for the latest step.':'The tool is checking game files.')
            hyOperation('Progress',progress.stage);s.stage=progress.stage;hyHistory(progress.stage)
            if(downloader)log('Hytale · '+progress.stage)
            if(s.paint&&!s.progressFrame)s.progressFrame=requestAnimationFrame(()=>{
              s.progressFrame=0
              if(s.working)s.paint?.()
            })
          }
          if(params.stageRunning&&progress?.stage==='Package staged. Waiting for managed shutdown'){
            try{
              if(!active()||before!==identity()||s.cancelJob===params.job||s.job!==params.job)throw Error()
              await runServers('Stop',[launch])
              if(!stopped()||p.serverError||p.setup.revision!==expected||s.cancelJob===params.job)throw Error()
              stoppedForUpdate=true
              window.chrome.webview.postMessage({type:'tools.staged',job:params.job})
            }catch{
              diagnostic('ERROR','Could not confirm shutdown for the staged Hytale package. Installation cancelled.')
              window.chrome.webview.postMessage({type:'tools.cancel',job:params.job})
            }
          }
        },files)
        if(p.setup.revision!==expected)throw Error('Profile changed. Reload to check the latest settings.')
        if(result.cancelled){
          jobStatus='Interrupted'
          outcome('interrupted','Cancelled. Check the current files before retrying.')
          return result.message||'Operation cancelled.'
        }
        if(downloader)log('Hytale · Completed '+params.op.replace(/([a-z])([A-Z])/g,'$1 $2'))
        if(operation==='PzMod'&&params.op==='Workshop')return result.message
        if(operation==='PzMod'){
          if(params.op==='Details'||params.op==='PreviewImport'){
            if(result.cancelled)return
            if(!result.item)throw Error('No mod details returned. Check the source and try again.')
            s.pzItem=result.item
            return
          }
          if(['Add','Import'].includes(params.op)){
            s.modTab='Installed';s.pzItem=null;s.pzSearch='';s.pzFilter='All mods';s.pzOffset=0
          }
          const commands=state['Modded Spawner']
          if(commands?.tab==='Modded'){
            commands.loaded=null
            commands.selected=null
            commands.loading=null
            commands.paint?.()
          }
        }
        if(result.profileRevision)p.setup.revision=result.profileRevision
        s.inspected=p.setup.revision
        s.data=result
        if(p.id==='hy'){
          if(params.op==='Search'){
            if(s.cfDraft)s.cfDraft.results=result.projects||[]
            else s.discovery=result.projects||[]
          }
          if(result.message&&!result.failedChecks)hyHistory(result.message)
          if(inspect||params.op==='Link')s.cfDraft=null
          if(inspect)s.cfStale=false
          if(params.op==='CheckMods'&&result.failedChecks>0){
            outcome('partial','Some projects could not be checked. Review the mod list before updating.')
            throw Error(result.message||result.failedChecks+' CurseForge checks failed. Review the mod list.')
          }
          if(params.op==='Files'&&result.hytale?.all===false)outcome('partial','Verification found missing files. Review Install before starting.')
          if(result.serverUpdated||['Add','Delete','Toggle','SaveDownloader','Notes','DownloaderUpdate','DownloaderReauthorize','Link','UpdateMod','CheckMods'].includes(params.op))jobStatus='Succeeded'
          if(params.op==='Notes')s.dirtyNote=null
          if(['Delete','Toggle','UpdateMod'].includes(params.op))s.mod=null
          updated=result.serverUpdated===true
          if(updated&&params.stageRunning&&params.startAfter){
            if(!stoppedForUpdate||!stopped()||s.cancelJob===params.job||!profiles.includes(p))throw Error('Update succeeded. Restart skipped. Review Server Control.')
            hyOperation('Progress','Starting server')
            s.job=null;s.stage='Update complete. Starting via Server Control.';stage('pending',s.stage);s.paint?.()
            try{await runServers('Start',[{p,pid:p.pid,started:p.started,revision:expected}])}
            catch{throw Error('Update succeeded. Restart failed. Check Server Control.')}
            if(!p.online||p.serverError||p.setup.revision!==expected||!profiles.includes(p))throw Error('Update succeeded. Restart was not confirmed. Check Server Control.')
            hyHistory('Update succeeded. Server process started. Check Server Control for readiness.')
            return result.message+' Process started. Check Server Control for readiness.'
          }
        }
        return result.message
      }catch(error){
        if(updated)outcome('partial','Installation succeeded. Check Server Control before starting again.')
        jobStatus=updated?'Succeeded':/cancellation requested|interrupted|timed out/i.test(error.message)?'Interrupted':'Failed'
        if(p.id==='pz'&&(inspect||!['Workshop','Details','PreviewImport','Add','Import'].includes(params.op)))s.data=null
        if(p.id==='hy'){
          hyHistory(error.message)
          if(inspect)s.data=null
          if(params.op==='UpdateMod'||(['Link','CheckMods'].includes(params.op)&&/refresh failed/i.test(error.message)))s.cfStale=true
        }
        throw error
      }finally{
        if(p.id==='hy'&&!inspect&&s.working)hyOperation(jobStatus)
        s.auth=null;s.job=null;s.working=null
      }
    },['Hytale','PzMod'].includes(operation)?operation+' '+params.op:operation)
  }
  function modTabs(change){
    s.modTab??='Installed'
    window.eccModView.tabs(body,s.modTab,tab=>{
      if(s.busy)return
      const activate=()=>{
        clearTimeout(s.cfTimer)
        s.modTab=tab;s.mod=null;s.cfDraft=null;s.cfReleases=null;s.pzItem=null;body.scrollTop=0
        if(['mc','hy'].includes(p.id)&&['Downloads','Updates'].includes(tab)){
          s.modHistory=null
          draw();loadModHistory()
        }else draw()
      }
      if(change)change(activate)
      else activate()
    })
  }
  function modCatalog(rows,provider,empty,actions,search=true,more){
    const id=s.modTab==='Discover'&&s.cfReleases?'selectedRelease':'selectedMod:'+s.modTab
    const enrich=s.modTab==='Installed'&&rows.length&&['mc','hy'].includes(p.id)
    const source=lan?s.inventory:s.data
    if(enrich&&source){
      if(s.identification?.source!==source)s.identification={source}
      for(const item of rows){
        item.updateStatus='Checking…'
        item.confidence=item.origin==='ECC managed'?'Verified installation receipt':
          item.providerProjectId?'Project link only':'Unverified local file'
      }
    }
    if(enrich&&!lan&&p.setup.editionId!=='bed'){
      const localActions=actions
      actions=item=>{
        const controls=localActions?.(item)
        if(!item.adoption)return controls
        return row(btn('Review releases',()=>reviewInstalledRelease(item,source),'primary'),controls)
      }
    }
    const view=window.eccModView.catalog(body,{rows,provider,empty,actions,search,more,title:s.modTab,gameId:p.id,
      selected:s[id],onSelect:item=>{s[id]=item.id}})
    if(enrich&&source&&view)identifyInstalled(s.identification,rows,view)
    return view
  }
  async function identifyInstalled(scan,rows,view){
    const revision=p.setup.revision
    if(!scan.task)scan.task=(async()=>{
      const started=performance.now()
      diagnostic('DEBUG','Checking installed file identities with CurseForge.')
      try{
        const reply=lan?await lan.mods('identify',{version:scan.source.version}):
          (await window.toolRequest('game',p,{operation:'Mod',op:'Identify',automatic:true,
            gameVersion:s.gameVersion||'',loader:p.id==='hy'?'Hytale':s.modLoader||''})).result
        if(!Array.isArray(reply?.items))throw Error('No provider response')
        diagnostic('CONTEXT','Completed read-only CurseForge inventory lookup for '+rows.length+' files.')
        return reply
      }catch{
        diagnostic('ERROR','CurseForge lookup unavailable. Installed files remain unchanged.')
        return {items:[],message:'CurseForge lookup unavailable. Check your API key and connection, then refresh installed mods.'}
      }finally{diagnostic('PERF','CurseForge inventory lookup',performance.now()-started)}
    })()
    const result=await scan.task
    if(!view.isConnected||scan!==s.identification||revision!==p.setup.revision)return
    const matches=new Map()
    for(const match of result.items){
      const key=lan?match.key:(match.disabled?'off:':'on:')+match.name
      matches.set(key,matches.has(key)?null:match)
    }
    for(const item of rows){
      const filename=item.searchName||item.name
      const match=matches.get(lan?item.key:(item.status==='Disabled'?'off:':'on:')+filename)
      item.updateStatus=match?.status||'Unchecked'
      if(!/^[1-9]\d*$/.test(match?.projectId)||!/^[1-9]\d*$/.test(match.fileId))continue
      const recordedProject=item.providerProjectId||item.file?.projectId
      const recordedFile=item.providerFileId||item.file?.providerFileId
      if(recordedProject&&String(recordedProject)!==String(match.projectId)||
         recordedFile&&String(recordedFile)!==String(match.fileId)){
        item.updateStatus='Review mismatch'
        item.confidence='Project or release mismatch'
        item.identityConflict=true
        continue
      }
      item.exactFile=true
      const file=item.file
      if(!lan&&file?.enabled===true&&/[.]jar$/i.test(filename)&&!file.modified&&!file.changed&&
        !file.managed&&!match.managed&&file.origin!=='pack'&&match.origin!=='pack'&&match.side!=='Client'&&
        (p.id==='hy'||file.origin==='manual'&&scan.source.minecraft?.protectedPack===false&&!minecraftBarrier())){
        item.adoption={name:filename,fileId:String(match.fileId),projectId:String(match.projectId)}
      }
      item.searchName=filename
      item.name=match.displayName||item.name
      item.author=match.author||item.author
      item.version=match.release||item.version
      item.latestVersion=match.latest
      item.providerCategory=match.category
      if(!lan&&match.thumbnail)item.thumbnail=match.thumbnail
      if(['Server','Both','Client'].includes(match.side))item.side=match.side
      item.compatible=match.compatible||[match.gameVersions,match.loaders].filter(Array.isArray).flat().join(', ')
      for(const kind of ['required','optional','conflicts'])if(Array.isArray(match[kind]))item[kind]=match[kind]
      item.providerProjectId=match.projectId;item.displayFileId=match.fileId;item.confidence='Exact fingerprint and SHA-1 match'
      item.description=[match.description,filename,'CurseForge project '+match.projectId+' · File '+match.fileId].filter(Boolean).join(' · ')
    }
    const message=result.needsKey?'Save a CurseForge API key in Settings on the server PC to identify files and check updates. Local inventory remains available.':result.message
    if(message)view.before(el('small','gt-talk',message))
    view.refreshMetadata?.()
  }
  function reviewInstalledRelease(item,source){
    if(!item.adoption||s.data!==source||item.identityConflict||!source.files?.includes(item.file)||!item.file.enabled)
      return note('Refresh the installed files and verify this release again.',true)
    const {projectId}=item.adoption
    const project={id:projectId,name:item.name,side:item.side,author:item.author,thumbnail:item.thumbnail,description:item.description}
    const loader=p.id==='hy'?'Hytale':s.modLoader||''
    modRequest('Versions',{projectId,packs:false,gameVersion:(s.gameVersion||'').trim(),loader},result=>{
      if(!Array.isArray(result.versions)||s.data!==source)throw Error('Refresh the installed files before reviewing releases.')
      s.modTab='Discover';s.cfPacks=false;s.selectedRelease=null
      s.cfReleases={project,name:result.name||project.name,versions:result.versions,adoption:item.adoption}
    })
  }
  // Re-read the worker's transaction journal on entry. Never infer ownership
  // from filenames, cached archives or provider search results.
  async function readModHistory(){
    const revision=p.setup.revision
    s.modHistory=null
    const {result}=await window.toolRequest('game',p,{operation:'Mod',op:'History'})
    if(p.setup.revision!==revision||!Array.isArray(result?.history))throw Error('Could not verify mod history. Refresh this profile.')
    s.modHistory=result.history
  }
  function loadModHistory(){
    return run('Read mod history',readModHistory)
  }
  function modProgress(event){
    const label=event?.stage
    if(typeof label!=='string'||!/^(Staging bytes|Preparing files|Downloading files) \d{1,12}\/\d{1,12}$/.test(label))return
    s.modStage=label
    if(!s.modFrame)s.modFrame=requestAnimationFrame(()=>{
      s.modFrame=0
      if(s.busy&&s.modStage){
        const valid=measured(s.modStage)
        if(!valid)stage('progress','Waiting for the next confirmed file count.')
        note((valid?s.modStage:'Processing files')+(s.work?.cancelMod?' · Cancel in Operations':''))
      }
    })
  }
  function modRequest(op,params,receive,files){
    const write=op==='Apply'||op==='Restore'||op==='Manage'
    return fileRun(op+' · Mods',async()=>{
      if(write&&!stopped())throw Error('Stop the server and verify its status before changing files.')
      const revision=p.setup.revision
      if(write){
        s.modPlan=null
        s.modHistory=null
      }
      if(op==='Plan'||op==='Apply')params={...params,job:crypto.randomUUID()}
      s.work.cancelMod=!!params.job&&!!window.eccOperations?.trackMod
      let confirmed=false
      try{
        const work=s.work
        const {ok,result}=await fileRequest({operation:'Mod',op,...params},event=>{
          if(s.busy&&work===s.work&&revision===p.setup.revision)modProgress(event)
        },op==='Plan'?files:undefined)
        if(revision!==p.setup.revision)throw Error('The profile changed. Check the new inventory and history.')
        if(!result||(ok===false&&!result.cancelled))throw Error('The desktop did not confirm this operation. Review Downloads before retrying.')
        if(result.cancelled)outcome('interrupted',write?'Cancelled. Check Downloads for recovery before retrying.':'Preview cancelled. No changes applied.')
        else confirmed=true
        if(!write)return result.cancelled?'Preview cancelled. No changes applied.':receive(result)
        // Keep cancelled or unconfirmed choices available for a fresh preview.
        if(op==='Apply'&&!result.cancelled&&!params.packs&&s.reviewSelection?.revision===revision){
          for(const target of params.targets||[])s.reviewSelection.ids.delete(String(target.projectId))
        }
        const completion=result.cancelled?'Change cancelled. Review recovery status in Downloads.':
          result.message||(op==='Restore'?'Backup restored.':'Changes applied.')
        log('Mods · '+(result.cancelled?'Cancelled. Review Downloads.':op==='Restore'?'Restored. Check files before restarting.':'Applied. Review Downloads before starting.'),result.cancelled?'WARN':'INFO')
        return completion+(result.cancelled||params.packs||/start/i.test(completion)?'':' Restart affected processes to load file changes.')
      }catch(error){
        if(op==='Manage')throw Object.assign(Error((error.message||'The file change was not confirmed.')+' Review recovery in Downloads before retrying.'),{journal:error.journal})
        throw error
      }finally{
        s.modStage=null
        if(write&&p.setup.revision===revision){
          stage('pending','Refreshing file history and installed versions.')
          if(p.id==='spt')s.tab='Downloads'
          else{s.modTab='Downloads';s.mod=null;s.cfReleases=null}
          try{await readModHistory()}
          catch{
            if(confirmed)outcome('partial','The change completed. Refresh Downloads to check the history.')
            diagnostic('ERROR','Could not reload transaction history. Refresh Downloads before retrying.')
          }
          if(p.id==='spt')s.initialized=false
          else{
            try{
              const refresh=await window.toolRequest('game',p,{operation:'Inspect'})
              if(p.setup.revision===revision){
                s.data=refresh.result;s.inspected=revision;s.cfStale=false
              }
            }catch{
              if(confirmed)outcome('partial','The change completed. Refresh the inventory before making more changes.')
              s.data=null;s.inspected=revision
              diagnostic('ERROR','Refresh the server inventory before making more changes.')
            }
          }
        }
      }
    },'Mod '+op)
  }
  function modHistory(refresh=loadModHistory){
    const history=s.modHistory
    const section=el('details','mv-history')
    section.open=p.id==='mc'||!!history?.some(entry=>entry.Status==='Interrupted')
    section.append(el('summary','','Install history & recovery'+(history?' · '+history.length:'')))
    section.append(row(btn('Refresh history',refresh),el('small','gt-talk',lan?'Review all files and restore backups on the server PC.':!stopped()?'Stop the server to restore a backup.':'A restore verifies the current files first.')))
    body.append(section)
    if(!history?.length){
      section.append(el('p','gt-talk',history?'No recorded transactions for this profile.':'History unavailable. Refresh before making changes.'))
      return
    }
    const list=el('div','mv-receipts')
    section.append(list)
    let offset=0
    function more(){
      for(const entry of history.slice(offset,offset+20)){
        const when=new Date(entry.CreatedUtc)
        const stamp=Number.isFinite(when.getTime())?when.toLocaleString():'Date unavailable'
        const scope=({SptServer:'SPT server',SptClient:'SPT client / headless',MinecraftPack:'Minecraft server pack',HytalePack:'Hytale server pack'})[entry.Kind]||entry.Kind
        const location=!lan&&/^(?:active-)?[1-9]\d*$/.test(entry.PackId)?
          (entry.PackId.startsWith('active-')?'Current server · Project '+entry.PackId.slice(7):'ECC-ServerPacks/'+entry.PackId):''
        const label=[scope,location,entry.Status,stamp,entry.Files+' files',entry.RestartRequired?'Restart required':''].filter(Boolean).join(' · ')
        const names=(entry.Packages||[]).map(item=>[item.Name||item.Path,item.State].filter(Boolean).join(' · ')).filter(Boolean)
        const item=group('gt-read',el('strong','',label),el('small','',names.join(', ')||entry.Id))
        if(!lan&&entry.CanRestore===true&&entry.Id)item.append(btn('Restore backup',()=>confirm('Restore '+label+' for '+p.profile+'?\n'+names.join(', ')+'\nThe worker checks the recorded files before undoing this change. Restart affected processes afterward.',
          'Restore',()=>modRequest('Restore',{transactionId:entry.Id})),'',stopped()))
        list.append(item)
      }
      offset+=20
      if(offset<history.length)list.append(btn('Show older changes',e=>{e.currentTarget.remove();more()}))
    }
    more()
  }
  function sourceUrl(value){
    if(typeof value!=='string'||value.length>512)return ''
    const project=p.id==='spt'?/^https:\/\/sp-mod\.com\/mod\/[1-9]\d*\/[A-Za-z0-9_.%-]+\/?$/:
      /^https:\/\/(?:www\.)?curseforge\.com\/(?:minecraft|hytale)\/(?:mc-mods|server-mods|mods|modpacks|packs)\/[A-Za-z0-9_-]+\/?$/
    return project.test(value)&&!value.includes('..')?value:''
  }
  function copySource(source,caption='Copy source URL'){
    return source&&btn(caption,async()=>{
      try{await navigator.clipboard.writeText(source);note('Project link copied.')}
      catch{note('Select the source URL in the details pane to copy it manually.',true)}
    })
  }
  function minecraftBarrier(){
    if(p.id!=='mc')return ''
    const mc=s.data?.minecraft
    if(mc?.protectedPack)return 'Protected modpack. Use Update modpack to review a complete server release.'
    if(mc?.loader==='Vanilla')return 'Vanilla cannot load mod JARs. Set up Forge, NeoForge, Fabric or Quilt in a separate profile first. ECC leaves the launcher unchanged.'
    if(mc?.loader==='Mixed')return 'Multiple loaders detected. Verify the active server and keep each loader in a separate profile before adding JARs.'
    return ''
  }
  function compatibilityIssue({packs,gameVersion,loader}){
    if(packs)return ''
    if(minecraftBarrier())return minecraftBarrier()
    if(!gameVersion||!loader)return 'Enter the exact game version and select the active loader.'
    const mc=p.id==='mc'&&s.data?.minecraft
    if(mc?.version&&mc.version!=='Unknown'&&mc.version!==gameVersion)return 'Use the detected game version or refresh the profile.'
    if(mc?.loader&&mc.loader!=='Unknown'&&mc.loader!==loader)return 'Use the detected loader or refresh the profile.'
    return ''
  }
  function cfCompatibility(find){
    const version=input('Exact game version',s.gameVersion||'')
    version.maxLength=64
    version.oninput=()=>{s.gameVersion=version.value}
    if(find)version.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing)find()}
    const fields=row(version)
    if(p.id==='mc'){
      const loader=select('Mod loader',['Choose loader','Forge','NeoForge','Fabric','Quilt'],s.modLoader)
      loader.onchange=()=>{s.modLoader=loader.selectedIndex?loader.value:''}
      fields.append(loader)
    }else fields.append(el('small','gt-talk','Loader · Hytale'))
    if(find)fields.append(btn('Filter releases',find))
    body.append(fields)
  }
  function previewChanges(targets,packs=false,optional=[],manualFile,updatePack=false,review={}){
    const gameVersion=packs?'':(s.gameVersion||'').trim()
    const loader=packs?'':p.id==='hy'?'Hytale':s.modLoader
    const params={targets,packs,gameVersion,loader,optional}
    if(updatePack)params.updatePack=true
    if(review.adoption)params.adoptFileId=review.adoption.fileId
    if(review.hytalePackTarget)params.hytalePackTarget=review.hytalePackTarget
    if(review.removeManual?.length)params.removeManual=review.removeManual
    const problem=compatibilityIssue(params)
    if(problem)return note(problem,true)
    if(manualFile){
      const [root]=targets
      const releases=s.cfReleases
      const release=releases?.versions.find(v=>String(v.id)===root?.fileId)
      if(packs||targets.length!==1||!release||releases.project.id!==root.projectId||release.manual!==true||
        release.available===true||release.side==='Client'||!manualFile.size||!/[.]jar$/i.test(manualFile.name)){
        return note('Select one original JAR for the exact restricted release. Refresh the release list if it changed.',true)
      }
      params.manual=true
    }
    const expected=identity()
    s.modPlan=null
    modRequest('Plan',params,result=>{
      const plan=result.plan
      if(!plan||!Array.isArray(plan.changes)||!Array.isArray(plan.issues)||!Array.isArray(plan.optional))throw Error('Incomplete change preview. Check the project and try again.')
      if(expected!==identity())throw Error('Profile or process changed. Preview the files again.')
      s.modPlan={params,plan,expected,review}
      outcome(plan.ok?'waiting':'partial',plan.ok?'Review the file changes before applying them.':'Resolve the preview issues before applying changes.')
      if(manualFile)modPreviewFiles.set(s.modPlan,manualFile)
      return plan.ok?'Review all required files and optional additions.':'Resolve the listed issues before applying changes.'
    },manualFile?[manualFile]:undefined)
  }
  function showModPlan(){
    const {plan,params,expected,review={}}=s.modPlan
    const manualFile=modPreviewFiles.get(s.modPlan)
    const local=plan.changes.filter(item=>item.manual===true)
    const matched=params.manual?manualFile&&local.length===1&&String(local[0].projectId)===params.targets[0].projectId&&
      String(local[0].fileId)===params.targets[0].fileId:!local.length
    const adoption=review.adoption
    const single=adoption&&params.targets[0]
    const fileMatch=adoption?!params.packs&&adoption.name===plan.adoptedJar&&single.projectId===adoption.projectId&&
      plan.changes.some(c=>String(c.projectId)===single.projectId&&String(c.fileId)===single.fileId):!plan.adoptedJar
    const packTarget=params.hytalePackTarget
    const selected=new Set(params.removeManual)
    const packMatch=packTarget?plan.hytalePackUpdate===true&&String(plan.changes[0]?.projectId)===params.targets[0].projectId&&
      (packTarget==='active'?plan.destination==='Active Hytale server folder':
        plan.destination?.replaceAll('\\','/')==='ECC-ServerPacks/'+params.targets[0].projectId)&&
      (plan.adoptingPack===true?[plan.replacedJars,plan.manualJars,plan.addedJars,plan.removedJars].every(Array.isArray)&&
        plan.removedJars.length===selected.size&&[...selected].every(name=>plan.manualJars.includes(name)&&plan.removedJars.includes(name)):
        plan.adoptingPack===false&&!selected.size):!plan.adoptingPack
    const ready=plan.ok===true&&plan.changes.length>0&&!plan.issues.length&&!!plan.token&&!!plan.destination&&matched&&fileMatch&&packMatch
    const back=()=>{s.modPlan=null;s.work=null;draw()}
    body.append(row(btn('Back',back),el('strong','gt-grow','Review changes · '+p.profile)),
      read('Destination',plan.destination||'Unavailable'),
      el(params.updatePack?'pre':'div',params.updatePack?'gt-code gt-log':'gt-talk',params.updatePack?packWarning(plan,params.targets[0].projectId):
        plan.adoptingPack?'Review the server pack and any extra removals before confirming. Worlds, settings and scripts stay in place. ECC backs up changed files first.':
        plan.hytalePackUpdate?'Update existing Hytale pack · Only managed mods in this pack folder change. Worlds, settings and scripts stay in place. Review publisher setup changes separately. Backups are verified before replacement.':
        params.packs?'Separate server pack folder. ECC will not run scripts or replace the existing server.':
        params.gameVersion+' · '+params.loader+' · Required dependencies are included. Existing files are checked before replacement. Restart to load changes.'))
    const panel=el('div','mv-plan')
    if(adoption)panel.append(el('div','mv-guidance','Manage '+adoption.name+' with ECC · CurseForge project '+adoption.projectId+
      ' · Installed file '+adoption.fileId+'. Confirming lets ECC manage this file and its future updates.'))
    if((!fileMatch||!packMatch)&&plan.ok)panel.append(el('div','gt-alert','The preview does not match the selected file or pack destination. Refresh and review it again.'))
    if(plan.hytalePackUpdate){
      if(packTarget&&packMatch){
        panel.append(el('strong','','Confirm project '+params.targets[0].projectId+' · '+plan.changes[0]?.name))
        for(const [label,files] of [['Replace',plan.replacedJars],['Add',plan.addedJars]]){
          if(files?.length)panel.append(read(label+' · '+files.length,files.join(' · ')))
        }
      }
      if(plan.adoptingPack&&packMatch){
        panel.append(el('p','gt-talk','ECC will manage the pack files after confirmation. Other manual files stay in place unless selected below.'))
        for(const name of plan.manualJars){
          const box=el('input')
          box.type='checkbox'
          box.checked=!!params.removeManual?.includes(name)
          box.onchange=()=>{
            const choices=new Set(params.removeManual)
            if(box.checked)choices.add(name)
            else choices.delete(name)
            previewChanges(params.targets,true,[],null,false,{...review,removeManual:[...choices]})
          }
          const label=el('label','gt-auto')
          label.append(box,'Remove '+name+' · Manual file')
          panel.append(label)
        }
      }
      const removed=plan.removedJars||[]
      panel.append(el('div','mv-removed','Remove '+removed.length+(plan.adoptingPack?' selected files':' previously managed files')+(removed.length?' · '+removed.join(' · '):'')))
    }
    if(manualFile)panel.append(el('div','mv-guidance','Selected local JAR · '+manualFile.name+' · '+window.eccModView.fileSize(manualFile.size)))
    if(!matched&&plan.ok)panel.append(el('div','gt-alert','The release no longer matches the selected file. Go back and choose the original JAR again.'))
    for(const issue of plan.issues)panel.append(el('div','gt-alert',issue))
    if(!plan.changes.length&&!plan.issues.length)panel.append(el('div','gt-talk','No changes are required.'))
    const names=new Map(plan.changes.map(change=>[String(change.projectId),change.name]))
    const dependencies=ids=>(Array.isArray(ids)?ids:[]).map(id=>names.get(String(id))||'Project '+id).join(', ')
    for(const item of plan.changes){
      const required=dependencies(item.required)
      const fileId=item.priorFileId?'File '+item.priorFileId+' → '+item.fileId:'File '+item.fileId
      const change=read(item.action+' · '+item.name+(item.manual?' · Local JAR':''),[item.version,item.path,'Project '+item.projectId,fileId,
        window.eccModView.fileSize(item.bytes),required?'Requires '+required:''].filter(Boolean).join(' · '))
      if(item.action==='update'||item.priorFileId){
        const added=dependencies(item.addedRequired),removed=dependencies(item.removedRequired)
        if(added)change.append(el('div','mv-added','New requirements · '+added))
        if(removed)change.append(el('div','mv-removed','No longer required · '+removed+' · Files kept'))
        if(!added&&!removed)change.append(el('small','',Array.isArray(item.addedRequired)&&Array.isArray(item.removedRequired)?
          'Required dependencies unchanged.':'Dependency changes unavailable.'))
        if(typeof item.changelog==='string'&&item.changelog.trim()){
          const notes=el('details','mv-changelog')
          notes.append(el('summary','','Release changelog'),el('p','',item.changelog))
          change.append(notes)
        }else change.append(el('small','','Changelog unavailable. Check the publisher’s release notes.'))
      }
      panel.append(change)
    }
    for(const dep of params.packs?[]:plan.optional){
      const box=el('input')
      box.type='checkbox'
      box.checked=params.optional.includes(String(dep.projectId))
      box.onchange=()=>{
        const optional=new Set(params.optional)
        if(box.checked)optional.add(String(dep.projectId))
        else optional.delete(String(dep.projectId))
        if(params.manual&&!manualFile){back();return note('Select the original JAR again.',true)}
        previewChanges(params.targets,params.packs,[...optional],manualFile,false,review)
      }
      const label=el('label','gt-auto')
      label.append(box,'Optional · '+dep.name)
      panel.append(label)
    }
    body.append(panel,el('small','gt-talk',stopped()?'Only install trusted mods. Mods can execute code.':'Stop the server before applying changes.'),
      row(btn('Cancel',back),btn(params.updatePack?'Back up and update server':plan.hytalePackUpdate?'Back up and update pack':adoption?'Confirm adoption':'Confirm changes',()=>{
        if(s.busy||s.modPlan?.plan!==plan)return
        if(!ready||!stopped()||expected!==identity()||compatibilityIssue(params)){back();return note('Status changed. Stop the server and preview again.',true)}
        if((params.updatePack&&plan.requiresProjectConfirmation)||plan.adoptingPack)params.confirmedProjectId=String(params.targets[0].projectId)
        if(plan.adoptingPack||adoption)params.confirmedAdoption=true
        modRequest('Apply',{...params,token:plan.token})
      },'primary',ready&&stopped())))
  }
  function packWarning(plan,id){
    const count=plan.oldJarCount,zip=plan.zip||plan.changes?.[0]?.fileId
    const removals=plan.removedJars||[]
    return (plan.requiresProjectConfirmation?'No verified local project ID. Check the publisher before confirming.\n':'')+
      'Confirm CurseForge project '+id+' for '+p.profile+' · Server ZIP '+zip+' · Minecraft '+plan.packGameVersion+' · '+plan.packLoader+
      '\nECC will back up changed files and replace the active mod set ('+count+
      ' JARs). Existing configs and worlds stay in place. No launcher scripts will run.\nJARs to remove · '+removals.length+'\n'+removals.join('\n')
  }
  // Both the button and near-end scroll use the same list, selection and in-flight guard.
  function discoveryPages(query,market,current,load,projectRow,render){
    const revision=p.setup.revision
    const valid=()=>query.isConnected&&s.paint===draw&&!s.busy&&revision===p.setup.revision&&
      query.value.trim()===market.text&&current()&&(!lan?.live||lan.live())
    const label=el('output','gt-talk')
    const next=btn('Load more',()=>view.loadMore())
    const ready=()=>{
      next.disabled=!market.more
      label.textContent=market.items.length+' loaded'+(market.more?' · Scroll for more':' · End of results')
    }
    async function more(){
      if(!market.more||!valid())return
      const page=market.page+1
      next.disabled=true
      label.textContent='Loading page '+page+'…'
      try{
        const result=await load(page)
        if(!valid()||market.page+1!==page)return
        if(!Array.isArray(result?.items)||result.needsKey||result.page!=null&&result.page!==page)
          throw Error('Unexpected catalog page')
        const seen=new Set(market.items.map(m=>String(m.id)))
        const added=result.items.filter(m=>{
          const id=String(m.id)
          if(seen.has(id))return false
          seen.add(id)
          return true
        })
        const rows=added.map(projectRow)
        market.items.push(...added)
        market.page=page
        market.more=!!result.more&&added.length>0&&market.items.length<5000
        ready()
        return rows
      }catch{
        if(valid())label.textContent='Page unavailable. Use Load more to retry.'
      }finally{
        if(!valid())ready()
        next.disabled=!market.more
      }
    }
    if(market?.more){ready();body.append(row(label,next))}
    const view=render((market?.items||[]).map(projectRow),market?.more?more:undefined)
    return view
  }
  function cfDiscover(mods){
    const title=p.id==='mc'?'Minecraft':'Hytale'
    const packs=!!s.cfPacks
    const strings=values=>Array.isArray(values)?values.filter(v=>typeof v==='string'&&v.trim()):[]
    const target=()=>s.cfPacks?{}:{gameVersion:(s.gameVersion||'').trim(),loader:p.id==='hy'?'Hytale':s.modLoader||''}
    const guidance={
      Server:'Server only. Players do not need this mod on their clients.',
      Client:'Client only. Install on the player’s device following the publisher’s instructions.',
      Both:'Install a matching release on the server and each player’s client.',
      Unknown:'Side unavailable. Check the publisher’s server and client requirements before installing.'
    }
    function projectRow(m){
      const side=Object.hasOwn(guidance,m.side)?m.side:'Unknown'
      return {id:String(m.id),providerProjectId:m.id,name:m.name,description:m.summary,game:title,author:m.author,
        category:m.category,downloads:m.downloads,status:'Project '+m.id,providerMeta:true,
        thumbnail:m.thumbnail,source:sourceUrl(m.source),side,guidance:packs&&p.id==='hy'?'Review the current server, an existing pack folder or a separate installation.':packs?'Server pack · Review the destination before confirming.':guidance[side],
        version:strings(m.gameVersions).join(', '),loader:strings(m.loaders).join(', ')}
    }
    function releases(project,adoption){
      const filter=target()
      return modRequest('Versions',{projectId:project.id,packs,...filter},result=>{
        if(!Array.isArray(result.versions))throw Error('Release list unavailable. Check the project and try again.')
        s.selectedRelease=null
        s.cfReleases={project,name:result.name||project.name,versions:result.versions,comparison:result.comparison,adoption}
      })
    }
    if(s.cfReleases){
      const {project,name,versions,adoption}=s.cfReleases
      body.append(row(btn('Back',()=>{s.cfReleases=null;if(adoption)s.modTab='Installed';draw()}),el('strong','gt-grow',name+' · '+project.id)))
      if(adoption)body.append(el('div','mv-guidance','Exact installed match · '+adoption.name+' · File '+adoption.fileId+
        '. Choose this release to manage it in place or review a different compatible release. ECC verifies the original file again.'))
      if(packs&&s.cfReleases.comparison)body.append(el('div','mv-guidance',s.cfReleases.comparison))
      if(!packs)cfCompatibility(()=>releases(project,adoption))
      else body.append(el('small','gt-talk',p.id==='mc'&&s.data?.minecraft?.protectedPack?
        'Update this server downloads the ZIP for review. Confirm to download again, back up and apply. Review install uses a separate folder.':
        p.id==='hy'?'Current server reviews the saved Hytale installation. Existing pack folder reviews ECC-ServerPacks/'+project.id+
          '. Review install creates a separate folder or updates a pack already managed there. Confirmation downloads the ZIP again.':
        'Choose a server file or a release with a paired server pack. ECC installs to an empty ECC-ServerPacks/'+project.id+' folder only.'))
      const rows=versions.map(v=>{
        const side=Object.hasOwn(guidance,v.side)?v.side:project.side
        const available=v.available===true&&(packs||side!=='Client')
        const manual=!packs&&!available&&v.manual===true&&side!=='Client'
        const reasons=[]
        if(manual)reasons.push('Automatic distribution unavailable. Obtain the exact authorized JAR from the publisher. ECC verifies it against this release before installation.')
        else if(!v.available&&(packs||side!=='Client'))reasons.push('Distribution unavailable. Review the publisher’s instructions and obtain permission before any manual download.')
        if(!available)reasons.push(project.source?'Copy the publisher URL for manual steps and the release changelog.':'Look up this project ID on CurseForge for instructions and the changelog.')
        if(!packs)reasons.push(minecraftBarrier()||guidance[side])
        else reasons.push('Only the dedicated server archive will be installed. Review publisher setup instructions before use.')
        return {...project,id:String(v.id),providerFileId:v.id,name:v.name,bytes:v.bytes,version:strings(v.versions).join(', '),side,
          loader:strings(v.loaders).join(', ')||project.loader,guidance:reasons.join(' '),
          description:[project.description,'CurseForge file '+v.id,v.description].filter(Boolean).join('\n'),
          status:available?(packs&&v.comparison||'Available'):manual?'Local JAR':side==='Client'?'Client only':'Unavailable',available,manual,required:v.required,optional:v.optional,conflicts:v.conflicts}
      })
      return modCatalog(rows,'CurseForge','No matching releases. Verify the exact game version and loader, or clear the filters.',v=>{
        const targets=[{projectId:project.id,fileId:v.id}]
        if(adoption)return row(btn('Review adoption',()=>previewChanges(targets,false,[],null,false,{adoption}),'primary',
          !minecraftBarrier()&&v.side!=='Client'&&(v.available||v.id===adoption.fileId)),copySource(project.source))
        if(packs&&p.id==='hy'){
          const review=target=>previewChanges(targets,true,[],null,false,{hytalePackTarget:target})
          return row(btn('Current server',()=>review('active'),'primary',v.available),
            btn('Existing pack folder',()=>review('folder'),'',v.available),
            btn('Review install',()=>previewChanges(targets,true),'',v.available),copySource(project.source))
        }
        if(packs&&p.id==='mc'&&s.data?.minecraft?.protectedPack){
          const mc=s.data.minecraft
          return row(btn('Update this server',()=>previewChanges(targets,true,[],null,true),'primary',
            v.available&&!mc.packConflict&&v.status!=='Recorded release'&&(!mc.packProjectId||String(mc.packProjectId)===String(project.id))),
            btn('Review install in separate folder',()=>previewChanges(targets,true),'',v.available))
        }
        const source=copySource(project.source,v.available?'Copy source URL':'Copy publisher URL')
        if(!v.manual)return row(btn('Review install',()=>previewChanges(targets,packs),'primary',v.available&&(packs||!minecraftBarrier())),source)
        const picker=el('input')
        picker.type='file';picker.accept='.jar';picker.hidden=true
        picker.setAttribute('aria-label','Publisher-authorized JAR')
        const expected=identity()
        picker.onchange=()=>{
          const selected=Array.from(picker.files)
          picker.value=''
          if(!selected.length||!picker.isConnected||s.busy)return
          if(selected.length!==1||expected!==identity())return note('Profile or selection changed. Review the release again.',true)
          localAction('Review selected JAR',()=>previewChanges(targets,false,[],selected[0]))
        }
        return row(picker,btn('Choose local JAR',()=>{
          const problem=compatibilityIssue(target())
          if(problem)return note(problem,true)
          picker.click()
        },'primary',!minecraftBarrier()),source)
      })
    }
    const query=input('Search '+title+' on CurseForge',s.discoveryQuery||'','search')
    query.placeholder='Search by name, project ID or CurseForge URL'
    query.maxLength=256
    const mode=select('Project type',['Mods','Server packs'],packs?'Server packs':'Mods')
    const category=select('Provider category',['All categories'])
    category.options[0].value=''
    for(const item of s.cfCategories||[])category.add(new Option(item.name,String(item.id),false,String(item.id)===s.cfCategory))
    category.hidden=!s.cfCategories?.length
    const find=(page=1,automatic=false)=>{
      clearTimeout(s.cfTimer)
      if(s.busy)return
      s.discoveryQuery=query.value
      s.discovery=null;s.cfMore=false
      const filters={query:query.value.trim(),packs:!!s.cfPacks,categoryId:s.cfCategory||'',...target()}
      return modRequest('Search',{...filters,page,automatic},result=>{
        s.cfNeedsKey=!!result.needsKey
        if(s.cfNeedsKey)return 'Add a CurseForge API key here or in Settings > CurseForge. Installed files are still available.'
        if(!Array.isArray(result.items))throw Error('No catalog response. Check the provider connection.')
        s.discovery=result.items
        s.cfFilters=filters;s.cfPage=page;s.cfFirst=page;s.cfMore=!!result.more&&page<200
        if(Array.isArray(result.categories)){
          // A filtered or empty page may omit the active category. Retain it
          // so the operator can always switch back to all categories.
          const current=s.cfCategories?.find(item=>String(item.id)===s.cfCategory)
          s.cfCategories=result.categories.slice()
          if(current&&!s.cfCategories.some(item=>String(item.id)===s.cfCategory))s.cfCategories.unshift(current)
        }
        return result.items.length+' projects on page '+page+'.'
      }).then(()=>{
        // Only follow an exact local ID after the operator requests a comparison.
        // A text search always waits for explicit project selection.
        const id=s.comparePackId
        if(!id||!packs||!automatic||filters.query!==id||s.cfNeedsKey||s.busy||
          !body.isConnected||s.paint!==draw||p.setup.revision!==revision||s.modTab!=='Discover')return
        s.comparePackId=null
        const matches=s.discovery?.filter(item=>String(item.id)===id)
        if(matches?.length===1)return releases(projectRow(matches[0]))
      })
    }
    mode.onchange=()=>{s.cfPacks=!!mode.selectedIndex;s.cfCategory='';s.cfCategories=[];find()}
    category.onchange=()=>{s.cfCategory=category.value;find()}
    query.oninput=()=>{
      s.discoveryQuery=query.value
      clearTimeout(s.cfTimer)
      s.cfTimer=setTimeout(()=>{if(query.isConnected&&!s.busy&&s.paint===draw)find()},650)
    }
    query.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing)find()}
    body.append(row(query,mode,category,btn('Search',()=>find(),'primary'),p.id==='hy'&&btn('Get More Mods',()=>game('Hytale',{op:'MoreMods'}))))
    if(!packs)cfCompatibility(()=>find())
    window.eccCurseForgeKey?.(body,()=>{
      if(query.isConnected&&s.paint===draw&&!s.busy)find(1,true)
    })
    if(s.cfNeedsKey){
      const keyPanel=body.querySelector('details.gt-images')
      if(keyPanel)keyPanel.open=true
    }
    const pageLabel=el('small','','Page '+s.cfPage)
    const next=btn('Next',()=>find(s.cfPage+1),'',!!s.cfMore)
    if(s.cfFirst>1||s.cfMore)body.append(row(btn('Previous',()=>find(s.cfFirst-1),'',s.cfFirst>1),pageLabel,next))
    if(!s.cfSearched&&!s.busy){
      s.cfSearched=true
      queueMicrotask(()=>{if(query.isConnected&&!s.busy&&s.paint===draw)find(1,true)})
    }
    // Limit retained pages and discard replies to a closed, replaced or edited view.
    const revision=p.setup.revision
    async function more(){
      const previous=s.discovery
      if(!s.cfMore||s.busy||!previous||previous.length>=5000||!query.isConnected||s.cfFilters?.query!==query.value.trim())return
      const page=s.cfPage+1,start=performance.now()
      next.disabled=true
      pageLabel.textContent='Loading page '+page+'…'
      diagnostic('DEBUG','Requesting the next provider catalog page.')
      try{
        const {result}=await window.toolRequest('game',p,{operation:'Mod',op:'Search',...s.cfFilters,page})
        if(!query.isConnected||s.busy||previous!==s.discovery||revision!==p.setup.revision||s.paint!==draw||
          s.cfFilters?.query!==query.value.trim())return
        if(!Array.isArray(result.items))throw Error('Missing provider page')
        const ids=new Set(previous.map(item=>String(item.id)))
        const added=result.items.filter(item=>{
          if(ids.has(String(item.id)))return false
          ids.add(String(item.id));return true
        })
        s.discovery.push(...added)
        s.cfPage=page;s.cfMore=!!result.more&&page<200
        diagnostic('CONTEXT','Loaded '+added.length+' additional catalog projects.')
        return added.map(projectRow)
      }catch{
        diagnostic('ERROR','Could not load more provider results. Earlier pages were retained.')
        if(query.isConnected)note('Could not load the next page. Check connectivity and use Next to retry.',true)
      }finally{
        diagnostic('PERF','Additional provider page',performance.now()-start)
        next.disabled=!s.cfMore
        pageLabel.textContent='Pages '+s.cfFirst+'–'+s.cfPage
      }
    }
    return modCatalog((s.discovery||[]).map(projectRow),
      'CurseForge',s.discovery?'No matches. Try another project name, version or loader.':'Use Search to load projects. Check the API key if the provider is unavailable.',m=>{
        const actions=row(btn('Releases',()=>releases(m),'primary'),copySource(m.source))
        if(p.id==='hy'&&!packs){
          const linked=mods.find(f=>String(f.projectId)===m.id)
          actions.append(linked?btn('Manage',()=>{s.mod=linked.fileId;draw()}):btn('Copy project ID',async()=>{
            try{await navigator.clipboard.writeText(m.id);note('Project ID copied. Use Link Mod CF on an installed JAR.')}
            catch{note('Copy the displayed project ID manually.',true)}
          }))
        }
        return actions
      },s.cfCategories?.length?'provider':'filters',more)
  }

  function managedUpdates(){
    const projects=new Map(),seen=new Set()
    for(const entry of s.modHistory||[]){
      if(entry.Status!=='Installed'||entry.PackId||entry.Kind!==(p.id==='mc'?'Minecraft':'Hytale'))continue
      for(const mod of entry.Packages||[]){
        const projectId=String(mod.ProjectId)
        if(!/^[1-9]\d*$/.test(projectId)||seen.has(projectId))continue
        // Newest first, including disabled/removed records. An earlier
        // installation must never resurrect a project in a bulk update.
        seen.add(projectId)
        if(mod.State==='Disabled'||mod.State==='Removed')continue
        projects.set(projectId,{id:'managed:'+projectId,name:mod.Name||'Project '+projectId,
          game:entry.Kind,category:'Managed',version:'File '+mod.FileId,status:'Review available releases',
          projectId,providerFileId:mod.FileId,description:'Recorded installation · '+mod.Path+'. Preview the latest compatible files before updating.'})
      }
    }
    const entries=[...projects.values()]
    // Selection belongs to this profile revision. Never trust a stale ID after a history refresh.
    if(s.reviewSelection?.revision!==p.setup.revision||s.reviewSelection?.prefix!==p.prefix||!s.reviewSelection)
      s.reviewSelection={revision:p.setup.revision,prefix:p.prefix,ids:new Set()}
    const selected=s.reviewSelection.ids
    if(Array.isArray(s.modHistory))for(const id of selected)if(!projects.has(id))selected.delete(id)
    if(entries.length){
      cfCompatibility()
      const review=btn('Review selected ('+selected.size+')',()=>{
        const group=entries.filter(m=>selected.has(m.projectId)).slice(0,64)
        diagnostic('CONTEXT','Mods · Checking up to 64 selected projects for compatible releases before confirmation.')
        if(group.length)previewChanges(group.map(m=>({projectId:m.projectId})))
      },'primary',selected.size>0&&!minecraftBarrier())
      const clear=btn('Clear selection',()=>{selected.clear();draw()},'',selected.size>0)
      const controls={selected,review,clear}
      for(const entry of entries)entry.review=controls
      body.append(row(review,clear,entries.length<=64&&btn('Review all updates',()=>{
        previewChanges(entries.map(m=>({projectId:m.projectId})))
      },'',!minecraftBarrier())),
        el('small','gt-talk','Choose managed projects in any order. Review up to 64 at a time in inventory order. Confirm each group separately. Manual files and packs stay separate.'))
    }
    body.append(row(btn('Refresh history',loadModHistory),!s.modHistory&&el('small','gt-talk','Refresh to verify managed projects.')))
    return entries
  }
  function reviewAction(m){
    const {selected,review,clear}=m.review
    const allowed=!minecraftBarrier()
    const toggle=btn(selected.has(m.projectId)?'Remove from review':'Select for review',()=>{
      if(selected.has(m.projectId))selected.delete(m.projectId)
      else selected.add(m.projectId)
      toggle.textContent=selected.has(m.projectId)?'Remove from review':'Select for review'
      toggle.setAttribute('aria-pressed',String(selected.has(m.projectId)))
      review.textContent='Review selected ('+selected.size+')'
      review.disabled=!allowed||!selected.size
      clear.disabled=!selected.size
      diagnostic('CONTEXT','Mods · '+selected.size+' projects selected for review. Installed files are unchanged.')
    },'',allowed)
    toggle.setAttribute('aria-pressed',String(selected.has(m.projectId)))
    return row(btn('Review update',()=>previewChanges([{projectId:m.projectId}]),'primary',allowed),toggle)
  }
  function minecraftMods(files){
    const mc=s.data?.minecraft||{}
    const verifiedVersion=mc.version&&mc.version!=='Unknown'?mc.version:''
    const detected=['Forge','NeoForge','Fabric','Quilt'].includes(mc.loader)?mc.loader:''
    const signature=JSON.stringify([p.setup.revision,mc.loader,mc.version,mc.protectedPack,mc.packName,mc.packVersion,mc.loaderVersion,mc.packProjectId,mc.packFileId,mc.packConflict])
    if(s.mcSignature!==signature){
      s.mcSignature=signature
      s.modLoader=detected
      s.gameVersion=detected?verifiedVersion:''
      s.cfSearched=false;s.discovery=null;s.cfReleases=null;s.cfMore=false
    }
    modTabs()
    const warning=minecraftBarrier()
    if(mc.protectedPack){
      const version=mc.packVersion?(mc.packVersion+(mc.packVersionSource==='folder'?' (inferred from folder)':'')):'unknown'
      const details=['Pack '+(mc.packName||'unknown')+(mc.packNameSource==='folder'?' (inferred from folder)':''),'Pack version '+version,'Minecraft '+(verifiedVersion||'unknown'),
        [mc.loader||'Unknown loader',mc.loaderVersion].filter(Boolean).join(' '),files.filter(f=>f.kind==='mod').length+' JARs']
      if(mc.packConflict)details.push('Manifest and CurseForge instance disagree. Verify the release manually.')
      else if(mc.packProjectId&&mc.packFileId)details.push('CurseForge project '+mc.packProjectId+' · File '+mc.packFileId)
      const summary=row(el('strong','gt-grow',details.join(' · ')))
      if(s.modTab==='Installed'||s.modTab==='Updates'){
        summary.append(btn('Update modpack',()=>{
          clearTimeout(s.cfTimer)
          s.modTab='Discover';s.cfPacks=true;s.cfSearched=false;s.cfReleases=null;s.discovery=null
          s.cfCategory='';s.cfCategories=[];s.cfMore=false;s.cfFirst=s.cfPage=1
          s.comparePackId=mc.packConflict?null:mc.packProjectId
          s.discoveryQuery=(!mc.packConflict&&mc.packProjectId)||(mc.packName&&!/\.(?:json|toml|yaml)$/i.test(mc.packName)?mc.packName:'')
          draw()
        },'primary',!s.busy))
      }
      body.append(summary)
    }
    if(warning)body.append(el('div','mv-guidance',warning))
    else if(!detected||!verifiedVersion)body.append(el('div','mv-guidance','Check the server version and loader in its startup log. Enter both before reviewing JARs.'))
    const mods=files.filter(f=>f.kind==='mod')
    if(s.modTab==='Installed'){
      const verified=f=>f.origin==='managed'&&f.managed===true&&!f.changed&&!f.modified&&
        /^[1-9]\d*$/.test(f.projectId)&&/^[1-9]\d*$/.test(f.providerFileId)
      const controls=item=>{
        const {file}=item
        if(item.identityConflict)return link('Server Manager')
        if(!verified(file)||warning||mc.protectedPack!==false||typeof file.enabled!=='boolean')return link('Server Manager')
        const change=action=>btn(action,()=>{
          const projectId=file.projectId,fileId=file.providerFileId
          const consequence=action==='Uninstall'?'Remove this JAR from the installation.':'The new state takes effect on the next start.'
          confirm(action+' '+file.name+' for '+p.profile+'?\nProject '+projectId+' · Release '+fileId+'\n'+consequence+
            '\nECC checks ownership, file contents and dependencies again. Review any manual dependents before continuing. Check Downloads for recovery.',
            action,()=>{
              if(item.identityConflict||!stopped()||minecraftBarrier()||!verified(file)||file.projectId!==projectId||file.providerFileId!==fileId||
                s.data?.minecraft?.protectedPack!==false||!s.data.files?.includes(file)){
                draw()
                return note('The server or inventory changed. Stop the server and refresh before retrying.',true)
              }
              modRequest('Manage',{action,projectId,fileId})
            })
        },'',stopped())
        return row(change(file.enabled?'Disable':'Enable'),change('Uninstall'),link('Server Manager'))
      }
      return modCatalog(mods.map(f=>{
        const managed=verified(f)
        const origin=managed?'ECC managed':f.origin==='pack'?'Modpack':f.origin==='manual'?'Manual':'Unverified'
        const context=managed?'Verified project '+f.projectId+' · Release '+f.providerFileId:
          f.origin==='pack'?'Pack ownership · '+(f.packName||f.packId||mc.packName||'Protected'):'No verified project match. Filenames do not establish provider identity.'
        return {id:f.name,name:f.name,file:f,origin,providerProjectId:managed?f.projectId:null,providerFileId:managed?f.providerFileId:null,category:origin,status:f.enabled?'Enabled':'Disabled',
          side:f.side||'Unknown',guidance:managed&&!stopped()?'Stop the server before changing managed files.':
            f.side==='Client'?'Client-only JAR. Verify its location with the publisher before starting the server.':'',
          version:f.version,loader:f.loader||mc.loader,game:'Minecraft '+(verifiedVersion||'· Version unavailable'),
          bytes:f.size,description:context}
      }),
        'Server files','No local JARs found in this server’s mods folder.',controls)
    }
    if(s.modTab==='Discover')return cfDiscover(mods)
    if(s.modTab==='Downloads')return modHistory()
    return modCatalog(managedUpdates(),'CurseForge','No recorded projects. Existing manual JARs are unchanged.',
      m=>reviewAction(m))
  }

  function editionInventory(metadata,files){
    const edition=p.setup.editionId
    const provider={bed:'Bedrock',ase:'Steam Workshop',asa:'CurseForge'}[edition]
    if(!provider||metadata?.id!==edition||metadata.readOnly!==true||!Array.isArray(files)){
      body.append(el('p','gt-alert','Edition or inventory changed. Refresh the saved server files before reviewing mods.'))
      return
    }
    const issues=metadata.issues||[]
    body.append(el('p','gt-talk','Read-only local inventory · '+provider+'. Downloads, client compatibility and loading remain unverified.'))
    if(issues.length)body.append(el('p','gt-alert',issues.join(' ')))
    else if(metadata.issueCount)body.append(el('p','gt-alert','Review '+metadata.issueCount+' inventory warnings on the server PC.'))
    // Keep these entries separate from Java project matching and writable plans.
    const rows=files.map((f,index)=>({id:String(index),name:f.name||provider+' '+f.projectId,
      status:f.status,version:f.version,category:f.category,description:provider+' · '+f.projectId+' · '+f.status}))
    window.eccModView.catalog(body,{rows,provider,title:'Local inventory',gameId:p.id,empty:'No local mod or pack references found.'})
  }
  function inspectView(){
    const mc=name==='Minecraft Mods'&&s.data?.minecraft
    body.append(row(el('strong','gt-grow',p.profile+' ['+p.prefix+']'+(mc?' · Minecraft '+(mc.version||'unknown')+' · '+(mc.loader||'Unknown')+(mc.packName?' · '+mc.packName:''):'')),btn('Refresh',()=>{
      if(p.id==='pz'){s.pzItem=null;s.pzMarket=null}
      game()
    },'',true,'refresh')))
    if(s.inspected!==p.setup.revision&&!s.busy){
      queueMicrotask(()=>{if(s.paint===draw&&!s.busy)game()})
      return
    }
    const data=s.data
    if(!data){
      if(name==='Minecraft Mods'&&s.modTab==='Downloads'){
        body.append(el('p','gt-alert','Inventory unavailable. Refresh before making further changes.'))
        return modHistory()
      }
      if(!lan&&p.id==='hy')body.append(btn('Reset downloader to installation folder',()=>confirm('Clear the saved downloader override?','Reset',()=>game('Hytale',{op:'SaveDownloader',downloader:''})),'',stopped()))
      return body.append(link('Server Manager'))
    }
    if(lan&&(!data.fika&&p.id==='spt'||!data.hytale&&p.id==='hy'||!data.files&&['vh','sf'].includes(p.id)))
      return body.append(el('pre','gt-code gt-log',data.facts.join('\n')))
    if(data.editionMods||['bed','ase','asa'].includes(p.setup.editionId))return editionInventory(data.editionMods,data.files)
    if(p.id==='spt')return fika(data.fika)
    if(name==='Minecraft Mods')return minecraftMods(data.files||[])
    if(p.id==='hy')return hytale(data.hytale,data.files||[])
    if(p.id==='pz')return workshop(data.pz)
    body.append(el('p','gt-talk','Manage your worlds and saves in game. This view lists the files ECC discovered.'))
    filesList(data.files||[])
  }
  // Keep the tool body as the only scroll container. Measure real card heights
  // so expanded file details, wrapped names and smaller windows stay usable.
  function pzWindow(list,render,nearEnd,position,heights){
    const top=el('div'),bottom=el('div'),visible=new Map()
    let items=[],frame=0,estimate=160
    list.classList.add('gt-pz-window')
    list.replaceChildren(top,bottom)
    function queue(){
      if(!frame)frame=requestAnimationFrame(paint)
    }
    const observer=new ResizeObserver(queue)
    observer.observe(list)
    function paint(){
      frame=0
      if(!list.isConnected){observer.disconnect();return}
      if(!body.clientHeight)return
      if(heights.width!==body.clientWidth){heights.width=body.clientWidth;heights.length=0}
      const offset=body.getBoundingClientRect().top-list.getBoundingClientRect().top
      let delta=0
      for(const [i,node] of visible){
        const h=node.offsetHeight
        if(node.getBoundingClientRect().bottom<body.getBoundingClientRect().top)delta+=h-(heights[i]??estimate)
        heights[i]=h
      }
      const offsets=[0]
      for(let i=0;i<items.length;i++)offsets.push(offsets[i]+(heights[i]??estimate))
      const total=offsets[items.length]
      let start=0,end=0
      while(start<items.length&&offsets[start+1]<offset+delta-600)start++
      end=start
      while(end<items.length&&offsets[end]<offset+delta+body.clientHeight+600)end++
      for(const [i,node] of visible)if(i<start||i>=end){
        observer.unobserve(node);node.remove();visible.delete(i)
      }
      top.style.height=offsets[start]+'px'
      bottom.style.height=(total-offsets[end])+'px'
      let next=bottom
      for(let i=end-1;i>=start;i--){
        if(!visible.has(i)){
          const node=group('',render(items[i]))
          visible.set(i,node);list.insertBefore(node,next);observer.observe(node)
        }
        next=visible.get(i)
      }
      if(delta)body.scrollTop+=delta
      if(total-offset-body.clientHeight<600)nearEnd?.()
    }
    body.onscroll=()=>{position?.(body.scrollTop);queue()}
    return (rows,append=false,scroll=0)=>{
      if(!append){
        for(const node of visible.values()){observer.unobserve(node);node.remove()}
        visible.clear()
        if(!scroll)heights.length=0
        bottom.style.height=rows.reduce((h,_,i)=>h+(heights[i]??estimate),0)+'px'
        top.style.height='0px'
        body.scrollTop=scroll
      }
      items=rows
      queue()
    }
  }
  function pzPreview(item){
    const panel=group('gt-pz-preview')
    if(item.artwork){
      const image=el('img')
      image.alt='';image.loading='lazy';image.decoding='async';image.referrerPolicy='no-referrer'
      image.onerror=()=>image.remove()
      image.src=item.artwork+'?imw=320&imh=320&ima=fit'
      panel.append(image)
    }
    const meta=[+item.updated>0?'Updated '+new Date(+item.updated*1000).toLocaleDateString():'',
      +item.bytes>0?(+item.bytes/1048576).toFixed(1)+' MiB':'',+item.subscriptions>0?(+item.subscriptions).toLocaleString()+' subscribers':'']
    panel.append(el('strong','',item.name||'Workshop '+item.workshopId),
      el('small','',[item.workshopId,...(item.tags||[])].join(' · ')),
      el('small','',meta.filter(Boolean).join(' · ')))
    return panel
  }
  function workshop(inventory){
    body.onscroll=null
    if(!inventory||!Array.isArray(inventory.mods))return body.append(el('p','gt-talk','No mod inventory returned. Refresh to scan the server.'))
    const {mods,configPath,configHash,complete}=inventory
    if(s.pzItem)return reviewPzMod(inventory,s.pzItem)
    modTabs()
    if(s.modTab==='Discover')return browsePzWorkshop()
    if(s.modTab==='Downloads'){
      const pending=new Set(mods.filter(m=>m.subscribed&&!m.installed&&m.workshopId).map(m=>m.workshopId))
      body.append(read('Steam acquisition',pending.size+' subscribed Workshop items missing locally. Steam retrieves files on the next Steam-enabled server start.'))
      if(pending.size)body.append(btn('Review missing items',()=>{s.modTab='Installed';s.pzBulk=true;s.pzFilter='Missing';s.pzSearch='';s.pzKind='All categories';draw()}))
      return importPzMod(inventory)
    }
    if(s.modTab==='Updates'){
      const ids=new Map()
      for(const m of mods)if(m.workshopId&&!ids.has(m.workshopId))ids.set(m.workshopId,m)
      const rows=Array.from(ids,([id,m])=>{
        const info=s.pzMetadata?.get(id)?.item
        return {id,name:info?.name||m.name,game:'Project Zomboid',category:'Workshop',description:info?.description||'Open Workshop details to review this release. Steam manages acquisition.',
          status:info?.updated?'Published '+new Date(+info.updated*1000).toLocaleDateString():'Check release',required:m.requires}
      })
      return modCatalog(rows,'Steam Workshop','No linked Workshop items.',m=>btn('View details',()=>game('PzMod',{op:'Details',workshopId:m.id}),'primary'))
    }
    const configured=m=>m.enabled||m.subscribed
    const cache=s.pzMetadata??=new Map()
    const modTags={
      'Maps & locations':/\b(maps?|towns?|locations?|spawn points?|tiles?)\b/i,
      'Weapons & armor':/\b(weapons?|guns?|firearms?|ammo|armor|armour|clothing)\b/i,
      'Vehicles':/\b(vehicles?|cars?|trucks?|motorcycles?|trailers?)\b/i,
      'Crafting & survival':/\b(crafting|building|food|cooking|farming|survival|loot|animals?)\b/i,
      'Interface & QoL':/\b(interface|ui|qol|quality of life|hud|inventory)\b/i,
      'Characters & traits':/\b(characters?|traits?|professions?|skills?|hair)\b/i,
      'Libraries & frameworks':/\b(libraries|library|framework|api|core|lib)\b/i,
      'Multiplayer':/\b(multiplayer|co-op|server)\b/i,
      'Audio & visuals':/\b(audio|sounds?|music|textures?|models?|graphics)\b/i
    }
    const kind=select('Mod category',['All categories',...Object.keys(modTags)],s.pzKind||'All categories')
    kind.title='Matches local mod names and IDs, plus Workshop titles and tags loaded while scrolling.'
    const topic=m=>{
      const remote=cache.get(m.workshopId)?.item
      return [m.name,m.id,remote?.name,...(remote?.tags||[])].join(' ').replace(/([a-z])([A-Z])/g,'$1 $2').replace(/[_-]/g,' ')
    }
    const categories={
      'All mods':()=>true,Configured:configured,Enabled:m=>m.enabled,
      Installed:m=>m.installed,Disabled:m=>m.installed&&!m.enabled,
      Missing:m=>configured(m)&&!m.installed,Workshop:m=>!!m.workshopId,
      Local:m=>m.installed&&!m.workshopId,'Shared items':m=>m.shared,
      'Requires mods':m=>m.requires?.length,Ambiguous:m=>m.ambiguous,
      'Build 41':m=>m.versions?.some(v=>/^41(\.|$)/.test(v)),
      'Build 42':m=>m.versions?.some(v=>/^42(\.|$)/.test(v))
    }
    const enabledItems=new Set(mods.filter(m=>m.enabled&&m.workshopId).map(m=>m.workshopId))
    const mutable=!!(configPath&&configHash&&stopped())
    const search=input('Search name, mod ID or Workshop ID',s.pzSearch||'','search')
    const filter=select('Mod status',Object.keys(categories),s.pzFilter||'All mods')
    const list=s.pzBulk?group('gt-pz-list'):body,pager=group('gt-row')
    const info=el('details','gt-pz-details')
    info.append(el('summary','','Server INI · '+(configPath||'Unresolved')),
      el('p','gt-talk','Enabled means listed in Mods. Workshop subscriptions come from WorkshopItems. Installed files can remain in Steam’s cache after removal from this profile.'))
    if(inventory.warnings?.length){
      info.open=true
      info.append(el('pre','gt-code gt-log',inventory.warnings.join('\n')))
    }
    body.append(row(el('strong','gt-grow',mods.filter(categories.Enabled).length+' enabled · '+mods.filter(categories.Installed).length+' installed · '+mods.filter(categories.Missing).length+' missing'),
      btn(s.pzBulk?'Catalog':'Bulk tools',()=>{s.pzBulk=!s.pzBulk;body.scrollTop=0;draw()}),
      btn('Open modded spawner',()=>{
      app('Modded Spawner')
    })),info)
    if(!mutable||!complete)body.append(el('p','gt-talk',!configHash||!configPath?'Select a unique server INI in the profile, then refresh.':!stopped()?'Stop the server and wait for a confirmed offline state before editing mods.':'Scan incomplete. Review the warnings before making changes.'))
    const metadataNote=el('small','gt-talk')
    const toolbar=group('gt-pz-toolbar',row(search,filter,kind),pager,metadataNote)
    if(s.pzBulk)body.append(toolbar,list)
    else body.append(metadataNote)
    // Query only the small mounted window, never the full installation. Shared
    // Workshop packages reuse one result without replacing checkboxes or drafts.
    const revision=p.setup.revision
    const activeList=()=>list.isConnected&&s.paint===draw&&revision===p.setup.revision
    function showMetadata(slot){
      const entry=cache.get(slot.dataset.workshop)
      if(!entry?.item||slot.entry===entry)return
      slot.entry=entry
      const preview=pzPreview(entry.item)
      const more=el('details','gt-pz-details')
      if(entry.item.description)more.append(el('summary','','Workshop summary'),el('p','gt-pz-description',entry.item.description))
      slot.replaceChildren(preview,...(entry.item.description?[more]:[]))
    }
    function queueMetadata(){
      if(!activeList())return
      clearTimeout(s.pzMetadataTimer)
      s.pzMetadataTimer=setTimeout(loadMetadata,120)
    }
    async function loadMetadata(){
      if(!activeList())return
      if(s.pzFetching){s.pzNextMetadata=queueMetadata;return}
      if(Date.now()<s.pzOfflineUntil){
        metadataNote.textContent='Steam previews unavailable. Local mod controls remain available.'
        return
      }
      s.pzOfflineUntil=0
      const ids=new Set()
      for(const slot of list.querySelectorAll('[data-workshop]')){
        showMetadata(slot)
        const id=slot.dataset.workshop
        if(!(cache.get(id)?.until>Date.now()))ids.add(id)
        if(ids.size===32)break
      }
      if(!ids.size)return
      s.pzFetching=true
      const start=performance.now()
      diagnostic('DEBUG','Loading metadata for '+ids.size+' visible Workshop packages.')
      try{
        const {result}=await window.toolRequest('game',p,{operation:'PzMod',op:'Metadata',workshopIds:[...ids]})
        if(p.setup.revision!==revision)return
        const found=new Map(result.items.map(item=>[item.workshopId,item]))
        for(const id of ids){
          const item=found.get(id)
          cache.set(id,{item,until:Date.now()+(item?1800000:300000)})
        }
        while(cache.size>2048)cache.delete(cache.keys().next().value)
        if(activeList()){
          metadataNote.textContent=''
          for(const slot of list.querySelectorAll('[data-workshop]'))showMetadata(slot)
        }
        diagnostic('CONTEXT','Loaded metadata for '+found.size+' Workshop packages.')
      }catch{
        s.pzOfflineUntil=Date.now()+60000
        if(activeList())metadataNote.textContent='Steam previews unavailable. Local mod controls remain available.'
        diagnostic('WARN','Workshop previews unavailable. Keeping local inventory visible.')
      }finally{
        s.pzFetching=false
        diagnostic('PERF','Workshop metadata batch',performance.now()-start)
        const next=s.pzNextMetadata;s.pzNextMetadata=null
        if(next)next()
        else if(activeList()&&!s.pzOfflineUntil)queueMetadata()
      }
    }
    const eligible=m=>mutable&&complete&&!m.ambiguous&&m.id&&(m.enabled||m.installed)
    const selected=new Set()
    let matches=[]
    function controls(){
      const rows=matches.filter(m=>selected.has(m))
      const candidates=matches.filter(eligible)
      const toggle=rows.length===candidates.length
      const batch=op=>{
        const targets=rows.filter(m=>m.enabled===(op==='Disable'))
        const label=op+' '+targets.length
        return btn(label,()=>confirm(label+' mods for '+p.profile+' ['+p.prefix+']?\n'+
          (op==='Enable'?'Add selected IDs and their Workshop subscriptions.':'Keep subscriptions and files.')+
          '\nECC will back up the INI. Changes apply on next start.\n\n'+targets.map(m=>m.id).join(', '),
          label,()=>game('PzMod',{op,configHash,selection:targets.map(m=>({id:m.id,workshopId:m.workshopId||''}))})),
          '',targets.length>0&&targets.length<=4096)
      }
      pager.replaceChildren(el('small','gt-grow',matches.length+' matches · '+rows.length+' selected'),
        btn(toggle?'Clear selection':'Select filtered',()=>{
          selected.clear()
          if(!toggle)for(const m of candidates)selected.add(m)
          for(const checkbox of list.querySelectorAll('input[type=checkbox]'))checkbox.checked=!toggle&&!checkbox.disabled
          controls()
        },'',!!candidates.length),batch('Enable'),batch('Disable'))
    }
    function item(m){
      const title=m.name||m.id||'Workshop item '+m.workshopId
      const flags=[m.enabled?'Enabled':m.installed?'Disabled':'',m.installed?'Installed':'Missing',m.subscribed?'Subscribed':'',m.shared?'Shared item':'',m.ambiguous?'Ambiguous':'']
      const check=el('input')
      check.type='checkbox';check.checked=selected.has(m);check.disabled=!eligible(m)
      check.onchange=()=>{if(check.checked)selected.add(m);else selected.delete(m);controls()}
      const label=el('label','gt-pz-check')
      label.append(check,el('strong','',title))
      const panel=group('gt-read gt-pz-item',label,el('small','',flags.filter(Boolean).join(' · ')))
      panel.dataset.state=m.ambiguous||!m.installed?'warning':m.enabled?'enabled':'disabled'
      if(m.id)panel.append(el('small','','Mod ID · '+m.id))
      if(/^[1-9]\d{0,19}$/.test(m.workshopId)){
        const slot=el('div','gt-pz-installed-preview')
        slot.dataset.workshop=m.workshopId
        panel.append(slot)
        showMetadata(slot)
        queueMicrotask(queueMetadata)
      }
      const detail=[m.folder,m.versions?.length?'Versions · '+m.versions.join(', '):'',m.requires?.length?'Requires · '+m.requires.join(', '):''].filter(Boolean)
      if(detail.length){
        const more=el('details','gt-pz-details')
        more.append(el('summary','','File details'),el('div','',detail.join('\n')))
        panel.append(more)
      }
      panel.append(manage(m,title))
      return panel
    }
    function manage(m,title){
      const actions=row()
      const send=op=>game('PzMod',{op,modId:m.id||'',workshopId:m.workshopId||'',configHash:configHash||''})
      if(m.workshopId)actions.append(btn('View details',()=>send('Details')),btn('Workshop ↗ '+m.workshopId,()=>send('Workshop')))
      const edit=(op,label,description)=>btn(label,()=>confirm(
        label+' · '+title+' ['+(m.id||m.workshopId)+']\n'+p.profile+' ['+p.prefix+']\n'+description+'\nChanges apply on the next start.',
        label,()=>send(op)),op==='Uninstall'?'gt-pz-remove':'',mutable&&!m.ambiguous&&(op!=='Uninstall'||!!complete))
      if(m.enabled&&m.id)actions.append(edit('Disable','Disable','Remove the mod ID from Mods. Keep any Workshop subscription and files.'))
      else if(m.installed&&m.id)actions.append(edit('Enable','Enable','Add the mod ID to Mods.'+(m.workshopId&&!m.subscribed?' Also add Workshop item '+m.workshopId+' to WorkshopItems.':'')))
      if(m.enabled||m.subscribed&&!enabledItems.has(m.workshopId))actions.append(edit('Uninstall','Uninstall from profile',
        'Remove this mod from the server INI. Remove its Workshop subscription only if no other enabled mod uses it. Shared Steam files stay on disk.'))
      return actions
    }
    if(!s.pzBulk){
      const rows=mods.map((m,i)=>{
        const meta=cache.get(m.workshopId)?.item
        return {id:String(i),entry:m,name:m.name||m.id||'Workshop '+m.workshopId,game:'Project Zomboid',
          author:m.author||meta?.author,modId:m.id,workshopId:m.workshopId,ambiguous:m.ambiguous,subscribed:m.subscribed,
          category:m.workshopId?'Workshop':'Local',status:!m.installed?'Missing':m.enabled?'Enabled':'Disabled',
          version:m.version,compatible:m.versions?.join(', '),description:[m.id,m.workshopId,m.description||meta?.description].filter(Boolean).join(' · '),
          required:m.requires}
      })
      return modCatalog(rows,'Steam Workshop','No configured or installed mods.',r=>{
        const controls=manage(r.entry,r.name)
        if(/^[1-9]\d{0,19}$/.test(r.entry.workshopId)){
          const slot=el('div','gt-pz-installed-preview')
          slot.dataset.workshop=r.entry.workshopId
          showMetadata(slot)
          queueMicrotask(()=>{
            if(!controls.isConnected)return
            controls.closest('.mv-details')?.querySelector('.mv-facts')?.prepend(slot)
            queueMetadata()
          })
        }
        return controls
      })
    }
    const byName=mods.map(m=>[m.name,m.id,m.workshopId,...(m.requires||[])].join(' ').toLowerCase())
    const display=pzWindow(list,item,null,y=>{s.pzScroll=y},s.pzHeights??=[])
    function paint(scroll=0){
      const text=search.value.trim().toLowerCase(),test=categories[filter.value]
      const category=modTags[kind.value]
      matches=mods.filter((m,i)=>test(m)&&(!category||category.test(topic(m)))&&
        (!text||byName[i].includes(text)||topic(m).toLowerCase().includes(text)))
      selected.clear()
      controls()
      display(matches,false,scroll)
    }
    let frame
    search.oninput=filter.onchange=kind.onchange=()=>{
      s.pzSearch=search.value;s.pzFilter=filter.value;s.pzKind=kind.value;s.pzOffset=0
      if(!frame)frame=requestAnimationFrame(()=>{frame=0;if(list.isConnected)localAction('Filter mod inventory',paint)})
    }
    paint(s.pzScroll||0)
  }
  function browsePzWorkshop(){
    const categories=['All','Build 40','Build 41','Build 42','Weapons','Vehicles','Maps','Items','Clothing/Armor','QOL','Multiplayer','Military','Models','Textures','Balance','Hardmode','Realistic','Animals','Audio','Building','Characters','Crafting','Farming','Food','Framework','Interface','Literature','Loot','Skills','Traits','Silly/Fun','Language/Translation','WIP','Misc']
    const query=input('Search Steam Workshop or enter item ID',s.pzQuery||'','search')
    const filter=select('Workshop category',categories,s.pzCategory||'All')
    const list=group('gt-pz-list'),pager=row(),info=el('output','gt-talk')
    info.setAttribute('role','status')
    const details=workshopId=>game('PzMod',{op:'Details',workshopId})
    body.append(group('gt-pz-toolbar',row(query,filter,btn('Search',()=>schedule(1))),info,pager),list)
    let current=null,loading=false
    const display=pzWindow(list,item=>{
        const card=group('gt-read gt-pz-item',pzPreview(item))
        if(item.description)card.append(el('p','gt-pz-description',item.description.slice(0,260)))
        card.append(row(btn('View details',()=>details(item.workshopId),'primary'),
          btn('Workshop ↗',()=>game('PzMod',{op:'Workshop',workshopId:item.workshopId}))))
        return card
      },()=>{
        if(!loading&&current?.more&&!s.busy)schedule(current.page+1)
      },y=>{s.pzMarketScroll=y},s.pzMarketHeights??=[])
    function paint(market,append=false,scroll=0){
      current=market
      loading=false
      pager.replaceChildren()
      if(market.more)pager.append(btn('Load more',()=>schedule(market.page+1)))
      info.textContent=market.items.length?market.items.length+' loaded'+(market.total?' of '+market.total:'')+(market.more?' · Scroll for more':' · End of results'):'No matches. Try another keyword or category.'
      display(market.items,append,scroll)
    }
    // Only the latest search can paint. A queued query supersedes older typing
    // without making the input inert or starting a second search worker.
    async function search(job){
      if(!list.isConnected||s.pzGeneration!==job.id||s.busy)return
      if(s.pzSearching){s.pzQueued=()=>search(job);return}
      const start=performance.now()
      diagnostic('DEBUG','Searching Project Zomboid Workshop listings.')
      s.pzSearching=true
      try{
        const {result}=await window.toolRequest('game',p,{operation:'PzMod',op:'Search',...job.params})
        if(!list.isConnected||s.pzGeneration!==job.id||p.setup.revision!==job.revision)return
        const market=result.market
        if(market.page!==job.params.page||!Array.isArray(market.items))throw Error('Unexpected Workshop page. Retry your search.')
        if(job.params.page>1&&current){
          const ids=new Set(current.items.map(m=>m.workshopId))
          const next=market.items.filter(m=>{
            if(ids.has(m.workshopId))return false
            ids.add(m.workshopId)
            return true
          })
          if(!next.length)market.more=false
          market.items=current.items.concat(next)
        }
        s.pzMarket={key:job.key,data:market}
        paint(market,job.params.page>1)
        diagnostic('CONTEXT','Displayed Steam Workshop search results. No server files changed.')
      }catch(e){
        diagnostic('ERROR','Steam Workshop search did not complete.')
        if(list.isConnected&&s.pzGeneration===job.id){
          info.textContent=e.message||'Search failed. Check Steam connectivity or enter a Workshop ID.'
          pager.replaceChildren(btn('Retry',()=>schedule(job.params.page)))
        }
      }finally{
        s.pzSearching=false
        diagnostic('PERF','Workshop search round trip',performance.now()-start)
        const next=s.pzQueued;s.pzQueued=null
        next?.()
      }
    }
    function schedule(page,delay=0,reuse=false){
      clearTimeout(s.pzTimer)
      const id=s.pzGeneration=(s.pzGeneration||0)+1
      s.pzPage=page;s.pzQuery=query.value;s.pzCategory=filter.value
      const params={query:query.value.trim(),category:filter.value,page}
      const key=JSON.stringify([params.query,params.category])
      if(reuse&&s.pzMarket?.key===key)return paint(s.pzMarket.data,false,s.pzMarketScroll||0)
      loading=true
      if(page===1){current=null;s.pzMarket=null;s.pzMarketScroll=0;display([])}
      pager.replaceChildren()
      const match=params.query.match(/^(?:https:\/\/steamcommunity\.com\/(?:sharedfiles|workshop)\/filedetails\/?\?id=)?([1-9]\d{0,19})(?:&.*)?$/i)
      if(match){
        info.textContent='Workshop item · '+match[1]
        if(!delay&&!reuse)return details(match[1])
        pager.append(btn('View details',()=>details(match[1]),'primary'))
        return
      }
      info.textContent=page===1?'Searching Steam Workshop…':'Loading more Workshop items…'
      const job={id,key,params,revision:p.setup.revision}
      s.pzTimer=setTimeout(()=>search(job),delay)
    }
    query.oninput=()=>schedule(1,500)
    query.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();schedule(1)}}
    filter.onchange=()=>schedule(1)
    schedule(1,0,true)
  }
  function importPzMod(inventory){
    const ok=!!inventory.configHash&&stopped()
    const area=group('gt-pz-drop',el('strong','','Drop a mod ZIP or extracted mod folder here'),
      el('small','','Choose a trusted source. ECC checks mod.info before you approve installation.'))
    const picker=el('input')
    picker.type='file';picker.accept='.zip';picker.hidden=true
    function inspect(files){
      if(!ok)return note('Check the server INI and stop the server before importing.',true)
      if(files.length!==1)return note('Choose one ZIP or folder at a time.',true)
      game('PzMod',{op:'PreviewImport',configHash:inventory.configHash},[files[0]])
    }
    picker.onchange=()=>{if(picker.files.length)inspect(picker.files)}
    area.ondragover=e=>{e.preventDefault();area.classList.toggle('over',ok)}
    area.ondragleave=()=>area.classList.remove('over')
    area.ondrop=e=>{
      e.preventDefault();area.classList.remove('over')
      localAction('Preview dropped mod',()=>inspect(e.dataTransfer.files))
    }
    area.append(picker,row(btn('Choose ZIP',()=>picker.click(),'primary',ok),
      btn('Choose folder',()=>game('PzMod',{op:'PreviewImport',pickFolder:true,configHash:inventory.configHash}),'',ok)))
    body.append(area,el('p','gt-talk',!ok?'Stop the server and select its server INI before importing.':'Windows may block drops into elevated ECC. Use Choose ZIP or Choose folder instead.'))
  }
  function reviewPzMod(inventory,item){
    const local=!!item.importHash
    const ids=[],options=group('gt-pz-list')
    const title=item.name||(local?'Local import':'Workshop '+item.workshopId)
    body.append(row(btn('Back',()=>{s.pzItem=null;draw()}),el('strong','gt-grow',title)))
    if(local&&item.files)body.append(el('small','',item.files.toLocaleString()+' files inspected · '+(item.bytes/1048576).toFixed(2)+' MiB · Preview expires after 30 minutes'))
    if(!local){
      body.append(pzPreview(item),btn('Workshop ↗ '+item.workshopId,()=>game('PzMod',{op:'Workshop',workshopId:item.workshopId})))
      if(item.description){
        body.append(el('p','gt-pz-description',item.description.slice(0,700)))
        if(item.description.length>700){
          const more=el('details','gt-pz-details')
          more.append(el('summary','','Read remaining description'),el('p','gt-pz-description',item.description.slice(700)))
          body.append(more)
        }
      }
    }
    if(item.warnings?.length)body.append(el('pre','gt-code gt-log',item.warnings.join('\n')))
    const missing=(item.dependencies||[]).filter(id=>!inventory.mods.some(m=>m.workshopId===id&&m.subscribed))
    if(missing.length){
      body.append(el('p','gt-talk','Add these required Workshop items first.'))
      for(const id of missing)body.append(btn('View required item '+id,()=>game('PzMod',{op:'Details',workshopId:id})))
    }
    const choices=item.mods||[]
    for(const m of choices){
      const label=el('label','gt-read gt-pz-check')
      const check=el('input')
      check.type='checkbox';check.checked=choices.length===1;check.value=m.id
      ids.push(check)
      label.append(check,el('strong','',m.id))
      const info=[m.name,m.requires?.length?'Requires · '+m.requires.join(', '):'',m.versions?.length?'Versions · '+m.versions.join(', '):''].filter(Boolean)
      if(info.length)label.append(el('small','',info.join(' · ')))
      options.append(label)
    }
    const manual=!local&&!choices.length?input('Mod ID from the Workshop description'):null
    if(manual)body.append(el('p','gt-talk','No mod ID was detected. Verify the exact Mod ID with the author. The Workshop number is a separate value.'),manual)
    else body.append(el('p','gt-talk','Select the mod IDs to enable. Some variants may be mutually exclusive.'),options)
    const ready=!!inventory.configHash&&stopped()&&!missing.length
    if(!inventory.configHash||!stopped())body.append(el('p','gt-talk','Check the profile INI and stop the server before adding mods.'))
    const summary=local?'Copy local mod files and update Mods.':'Update Mods and WorkshopItems. Project Zomboid downloads Workshop content on startup.'
    body.append(el('p','gt-talk',summary),btn('Add mod',()=>{
      const modIds=manual?[manual.value.trim()]:ids.filter(c=>c.checked).map(c=>c.value)
      if(!modIds.length||modIds.some(id=>!id||/[;\\\x00-\x1f]/.test(id)))return note('Select a valid mod ID.',true)
      const source=local?{op:'Import',importHash:item.importHash}:{op:'Add',workshopId:item.workshopId}
      confirm('Add mod · '+title+'\n'+p.profile+' ['+p.prefix+']\n'+modIds.join(', ')+'\n'+summary+'\nOnly install mods you trust.',
        'Add mod',()=>game('PzMod',{...source,modIds,configHash:inventory.configHash}))
    },'primary',ready))
  }
  function cfStatus(file){
    if(file.link==='Check failed')return 'Lookup failed'
    if(file.current)return 'No update at last check'
    return file.link==='Update avail'?'Update available':file.link
  }
  function filesList(files){
    const search=input('Filter files',s.fileSearch??'','search')
    const list=group('gt-list')
    function render(){
      const term=search.value.toLowerCase()
      const matches=files.filter(f=>f.name.toLowerCase().includes(term))
      const offset=s.fileOffset||0
      list.replaceChildren(row(el('small','gt-grow',matches.length+' files'),btn('Previous',()=>{s.fileOffset=offset-40;render()},'',offset>0),btn('Next',()=>{s.fileOffset=offset+40;render()},'',offset+40<matches.length)))
      for(const f of matches.slice(offset,offset+40)){
        const info=group('gt-read gt-grow',el('strong','',f.name),el('small','',(f.size!=null?window.eccModView.fileSize(f.size)+' · ':'')+(f.folder||'')))
        list.append(row(info))
      }
    }
    s.fileOffset=0
    search.oninput=()=>{s.fileSearch=search.value;s.fileOffset=0;render()}
    render()
    body.append(search,list)
  }
  function fika(info){
    if(!info)return
    function session(op){
      run(op+' Fika',async()=>{
        if(lan){
          const result=await lan.request('fika',{action:op,confirmed:true})
          s.sessionFacts=result.facts.join('\n')
          return s.sessionFacts
        }
        const result=await server('fika',{op})
        s.sessions={ids:result.pids,session:identity()}
        return result.message||'Fika status refreshed.'
      })
    }
    const ids=s.sessions?.session===identity()?s.sessions.ids:null
    body.append(read('Verify profile','Manager '+(info.installed?'detected':'not found')+' · Auto-start '+(info.enabled?'on':'off')+' · Server '+(p.online?'running':'stopped')),link('Server Manager'),
      grid(read('SPT',p.online?'Running':'Stopped'),read('Fika manager',info.installed?'Installed':'Not found')),
      ...(lan?[read('ECC-owned sessions',s.sessionFacts||'Check on the server PC.')]:[
      read('Manager executable',info.path||'Unavailable'),
      row(btn(info.enabled?'Disable auto-start':'Enable auto-start',()=>game('FikaPreference',{enabled:!info.enabled}),'',stopped()&&(info.installed||info.enabled)),
      btn('Check sessions',()=>session('Status'),'',active())),
      read('ECC-owned sessions',ids?(ids.length?'PID '+ids.join(', '):'None'):'Check sessions to refresh.')]),
      row(btn('Start manager',()=>confirm('Start the saved Fika manager?','Start',()=>session('Start')),'primary',active()&&info.installed&&!ids?.length),
      btn('Stop manager',()=>confirm('Stop the ECC-owned Fika session?','Stop',()=>session('Stop')),'',active())))
    if(!lan&&!stopped())body.append(el('small','gt-talk','Stop SPT to change the Fika preference.'))
  }
  function hytale(info,files){
    if(!info)return
    const call=(op,extra={},files)=>game('Hytale',{op,...extra},files)
    const mods=files.filter(f=>f.kind==='mod')
    const mod=s.mod&&mods.find(f=>f.fileId===s.mod)
    function discard(next){
      if(!s.dirtyNote)return next()
      confirm('Discard unsaved notes for '+s.dirtyNote.name+'?','Discard',()=>{s.dirtyNote=null;next()})
    }
    const mutate=(label,op,enabled,extra={})=>btn(label,()=>discard(()=>confirm(label+' for '+(extra.fileId?mod.name:p.profile)+'?',label,()=>call(op,extra))),'primary',enabled&&stopped())
    const navigation={Install:'folder',Updates:'refresh',Verify:'check',Login:'user',Config:'settings','Live output':'terminal'}
    tabs(lan?['Updates','Verify','Config']:Object.keys(navigation),navigation)
    const card=(label,...items)=>group('gt-hy-card',el('strong','',label),...items)
    if(s.tab==='Config')return body.append(card('Server configuration',
      row(link('Config Editor'),link('Server Manager'),!lan&&btn('Open folder',()=>call('Folder')))),
      card('Mod configuration',el('small','gt-talk',lan?'Review linked projects in Hytale Mods.':'Select a mod in Hytale Mods and choose Browse Configs.'),
        link('Hytale Mods')))
    if(s.tab==='Login')return body.append(card('Downloader access',
      read('Saved download login',info.loginState+' · remote approval unverified'),
      row(btn('Check Saved Download Login',()=>call('DownloaderAuthStatus')),mutate('Renew Download Login','DownloaderReauthorize',info.downloader)),
      el('small','gt-talk',!info.downloader?'Install the downloader first.':!stopped()?'Stop the server before renewing.':'Approve the device code in your browser when requested.')),
      card('Server authorization',el('small','gt-talk','Start the server in Server Control to request its separate login.'),link('Server Control')))
    if(!stopped())body.append(el('small','gt-talk',p.profile+' is running or busy. Server updates stage files before shutdown. Other file changes require a stopped server.'))
    if(s.tab==='Live output')return body.append(el('pre','gt-code gt-log',s.history?.join('\n')||'No manager activity yet. Server output appears in Live Logs.'))
    if(s.tab==='Mods'){
      modTabs(discard)
      if(s.cfStale)return body.append(el('p','gt-alert','Mod changes need verification. Refresh the installed files before retrying.'),el('pre','gt-code',s.history?.[0]||''))
      const check=()=>btn('Check Updates',()=>call('CheckMods'),'',stopped()&&mods.some(f=>f.projectId))
      if(!mod){
        if(s.modTab==='Discover')return cfDiscover(mods)
        if(s.modTab!=='Downloads'){
          const updates=s.modTab==='Updates'
          const managed=updates?managedUpdates():[]
          if(updates)body.append(row(check(),el('small','gt-talk','Last saved status. Stop the server to check linked mods.')))
          const entries=updates?mods.filter(f=>f.projectId&&!managed.some(m=>m.projectId===String(f.projectId))):mods
          return modCatalog([...managed,...entries.map(f=>({id:f.fileId,file:f,name:f.name,bytes:f.size,version:f.version,game:'Hytale',
            providerProjectId:f.projectId,status:updates?cfStatus(f):f.enabled?'Enabled':'Disabled',category:f.projectId?'CurseForge':'Local',
            description:[f.notes,cfStatus(f),f.projectId?'Project '+f.projectId:'Manual JAR'].filter(Boolean).join(' · ')}))],
            updates?'CurseForge':'Server files',updates?'No linked mods. Select an installed JAR and use Link Mod CF.':'No mods installed. Add a local JAR under Downloads.',
            m=>m.projectId?reviewAction(m):
              btn('Manage',()=>discard(()=>{s.mod=m.id;draw()}),'primary'))
        }
        modHistory()
        const picker=el('input')
        picker.type='file';picker.accept='.jar';picker.multiple=true;picker.hidden=true
        function add(list){
          const selected=Array.from(list)
          if(!stopped()||!selected.length||selected.length>64||selected.some(f=>!/[.]jar$/i.test(f.name)))return note('Stop the server and select 1–64 JARs.',true)
          discard(()=>confirm('Add '+selected.map(f=>f.name).join(', ')+'?','Add',()=>call('Add',{},selected)))
        }
        picker.onchange=()=>add(picker.files)
        const drop=el('div','gt-alert','Drop local JARs here')
        drop.ondragover=e=>e.preventDefault()
        drop.ondrop=e=>{e.preventDefault();add(e.dataTransfer.files)}
        body.append(picker,drop,row(btn('Add Mod',()=>picker.click(),'primary',stopped()),btn('Mod Folder',()=>call('ModFolder')),btn('Check Conflicts',()=>call('Conflicts'))))
        body.append(el('small','gt-talk','Local JARs are installed after confirmation. Use Updates for linked CurseForge releases.'))
        if(s.history?.length)body.append(el('pre','gt-code gt-log',s.history[0]))
        if(s.dirtyNote)body.append(btn('Discard retained draft for '+s.dirtyNote.name,()=>discard(draw)))
        return
      }
      const selected={fileId:mod.fileId}
      // Review only the selected JAR, before displaying the destructive prompt.
      const reviewMod=(label,op,prompt,enabled=true)=>btn(label,()=>discard(async()=>{
        const expected=identity()
        let reviewHash
        await run('Review installed JAR',async()=>{
          const {result}=await window.toolRequest('game',p,{operation:'Hytale',op:'Files',reviewFileId:mod.fileId})
          const item=result.files.find(f=>f.kind==='mod'&&f.fileId===mod.fileId)
          if(expected!==identity()||s.mod!==mod.fileId||!stopped()||!item||item.projectId!==mod.projectId||
            !/^[A-F0-9]{64}$/.test(item.reviewHash))throw Error('The mod or profile changed. Refresh the list before trying again.')
          reviewHash=item.reviewHash
        })
        if(reviewHash&&s.paint===draw&&expected===identity()&&s.mod===mod.fileId)
          confirm(prompt,label,()=>call(op,{...selected,reviewHash,...(op==='UpdateMod'?{projectId:Number(mod.projectId)}:{})}))
      }),'primary',stopped()&&enabled)
      const notes=el('textarea','gt-notes')
      notes.maxLength=4096
      notes.value=s.dirtyNote?.id===mod.fileId?s.dirtyNote.text:mod.notes||''
      notes.oninput=()=>{s.dirtyNote=notes.value===mod.notes?null:{id:mod.fileId,name:mod.name,text:notes.value}}
      body.append(read('Mod',mod.name),read('Version',mod.version),read('Saved CurseForge status',cfStatus(mod)+(mod.projectId?' · '+mod.projectId:'')),field('Notes',notes),
        row(btn('Back',()=>discard(()=>{s.mod=null;s.cfDraft=null;draw()})),
        btn('Open Selected',()=>call('OpenSelected',selected)),btn('Browse Configs',()=>call('Configs',selected)),
        mutate(mod.enabled?'Disable':'Enable','Toggle',true,selected),reviewMod('Delete Mod','Delete','Delete Mod for '+mod.name+'?'),
        btn('Save notes',()=>call('Notes',{...selected,notes:notes.value}),'primary',stopped())))
      const draft=s.cfDraft?.fileId===mod.fileId?s.cfDraft:null
      body.append(row(btn('Link Mod CF',()=>{
        s.cfDraft={...selected,query:mod.name.replace(/\.jar$/i,''),id:''}
        draw()
      },'',!draft),check(),btn('Open Mod Page',()=>call('ModPage',selected),'',!!mod.projectId),
      reviewMod('Update Mod','UpdateMod','Replace '+mod.name+' in '+p.profile+' with the latest JAR from CurseForge project '+mod.projectId+'? '+(mod.enabled?'This mod is enabled.':'This mod is disabled.'),
        !!mod.projectId&&!mod.current&&mod.link!=='Check failed')))
      if(!draft)return
      const query=input('Search CurseForge',draft.query,'search')
      query.maxLength=128
      const project=input('CurseForge project ID',draft.id)
      project.inputMode='numeric'
      const results=group('gt-list gt-cf-results')
      const search=()=>{
        if(!query.value.trim()||query.value.trim().length>128)return note('Enter a project name up to 128 characters.',true)
        draft.results=null;draft.id=''
        call('Search',{query:query.value.trim()})
      }
      query.oninput=()=>{draft.query=query.value;draft.results=null;results.replaceChildren();project.value=draft.id=''}
      query.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();search()}}
      project.oninput=()=>{draft.id=project.value}
      if(draft.results){
        if(!draft.results.length)results.append(el('small','','No matches. Try another name or enter the project ID.'))
        for(const item of draft.results)results.append(row(group('gt-read gt-grow',el('strong','',item.name+' · '+item.projectId),el('small','',item.summary)),
          btn('Select',()=>{project.value=draft.id=String(item.projectId);project.focus()})))
      }
      body.append(row(query,btn('Search',search)),results,row(project,btn('Link Selected',()=>{
        const id=project.value.trim()
        if(!/^[1-9]\d{0,9}$/.test(id)||Number(id)>2147483647)return note('Enter a valid numeric project ID.',true)
        const match=draft.results?.find(item=>String(item.projectId)===id)
        confirm('Link '+mod.name+' to '+(match?match.name+' · ':'')+'CurseForge project '+id+'?'+(mod.projectId?' This replaces the saved link.':''),'Link Selected',()=>call('Link',{...selected,projectId:Number(id)}))
      },'primary',stopped()),btn('Cancel',()=>{s.cfDraft=null;draw()})))
      return
    }
    body.append(grid(read('Downloader',info.downloader?'Present':'Missing'),read('HytaleServer.jar',info.server?'Present':'Missing'),read('Assets.zip',info.assets?'Present':'Missing')),
      el('small','gt-talk',(lan?info.downloader&&info.server&&info.assets:info.all)?'All files present. Integrity, login and startup remain unverified.':'Required files missing.'))
    if(s.tab==='Install'){
      const path=input('Downloader executable',s.pathDraft??info.path)
      path.oninput=()=>{s.pathDraft=path.value}
      body.append(card('Server installation',read('Installation',info.folder),
        row(mutate('Start Downloader','ServerUpdate',info.downloader),btn('Open folder',()=>call('Folder')),link('Server Control')),
        el('small','gt-talk',info.downloader?'Approve the downloader in your browser if prompted.':'Install the downloader below to begin.')),
        card('Downloader setup',
        field('Downloader executable · clear to use installation folder',path),
        row(btn('Save downloader path',()=>confirm('Save the downloader path for '+p.profile+'?','Save',()=>{s.pathDraft=null;call('SaveDownloader',{downloader:path.value.trim()})}),'',stopped()),
        mutate('Install / Update Downloader','DownloaderUpdate',true))))
    }else if(s.tab==='Updates'){
      const restart=el('input')
      restart.type='checkbox'
      restart.disabled=!active()||!info.server||!info.assets
      if(restart.disabled||s.restartSession!==identity())delete s.restartSession
      restart.checked=!!s.restartSession
      restart.onchange=()=>{s.restartSession=restart.checked?identity():null;draw()}
      const update=active()?btn('Update Server',()=>confirm('Download and stage files, then stop '+p.profile+' to install them? Players will disconnect.'+(restart.checked?' Restart after installation.':' Leave the server stopped.'),'Update Server',
        ()=>call('ServerUpdate',{stageRunning:true,startAfter:restart.checked})),'primary',info.downloader&&info.server&&info.assets)
        :mutate('Update Server','ServerUpdate',info.downloader)
      body.append(card('Server release',!lan&&field(active()?'Restart this running server after a successful update':'Offline installations stay stopped. Start from Server Control.',restart),
        row(btn('Check Server Update',()=>call('ServerCheck'),'',stopped()),!lan&&update)),
        card('Downloader release',row(btn('Downloader version',()=>call('DownloaderVersion'),'',stopped()),btn('Check Downloader Update',()=>call('DownloaderCheck'),'',stopped()),!lan&&mutate('Update Downloader','DownloaderUpdate',info.downloader))))
      if(lan)body.append(card('Mod updates',row(btn('Check Updates',()=>call('CheckMods'),'',stopped()),link('Hytale Mods'))))
    }else{
      body.append(row(btn('Verify files',()=>call('Files'),'',!lan||stopped()),!lan&&btn('Check Saved Download Login',()=>call('DownloaderAuthStatus'))))
    }
  }
  function draw(){
    if(lan?.live&&!lan.live())return
    if(lan?.revision&&p.setup.revision!==lan.revision){
      body.inert=false
      body.replaceChildren(el('p','gt-alert','Profile changed. Reopen the tool to refresh.'))
      return
    }
    try{
      const result=paintTool()
      if(s.work)s.showWork?.()
      return result
    }
    catch(error){
      diagnostic('ERROR',name+' · Rendering failed. Reopen the tool to refresh the view.')
      throw error
    }
  }
  function sptMods(){
    const view=window.eccModView
    const compareVersion=(installed,release)=>{
      const parse=value=>{
        const match=/^v?(\d{1,8}(?:\.\d{1,8}){1,3})(?:\+[\w.-]+)?$/i.exec(value||'')
        return match&&match[1].split('.').map(Number)
      }
      const a=parse(installed),b=parse(release)
      if(!a||!b)return 'Compare manually'
      for(let i=0;i<4;i++){
        const delta=(b[i]||0)-(a[i]||0)
        if(delta)return delta>0?'Newer version':'Older version'
      }
      return 'Same version'
    }
    const inventory=result=>{
      if(result.inventory){
        s.installed=result.inventory.installed||[]
        s.sptInfo=result.inventory
      }
      if(result.downloads)s.downloads=result.downloads
    }
    const request=(op,params={},local=null)=>fileRun(op+' · SPT Mods',async()=>{
      if(['PreviewInstall','Install','Enable','Disable'].includes(op)&&!stopped())throw Error('Stop SPT before changing installed mods.')
      const job=['PreviewInstall','Install'].includes(op)?crypto.randomUUID():undefined
      const revision=p.setup.revision
      let response
      try{
        const work=s.work
        work.cancelMod=!!job&&!!window.eccOperations?.trackMod
        response=await fileRequest({operation:'SptMod',op,...params,job},event=>{
          if(s.busy&&work===s.work&&revision===p.setup.revision)modProgress(event)
        })
      }finally{s.modStage=null}
      if(revision!==p.setup.revision)throw Error('Profile changed. Reload the SPT inventory.')
      const {result,ok}=response
      if(!result||(ok===false&&!result.cancelled))throw Error('The desktop did not confirm the SPT operation. Check the inventory and Downloads.')
      if(result.cancelled){
        outcome('interrupted','Cancelled. Verify current files and review Downloads.')
        return result.message||'Cancelled. Verify the current files and review Downloads.'
      }
      if(op==='PreviewInstall'){
        const preview=result.inventory?.preview
        if(!preview?.token||!['Server','Client','Mixed'].includes(preview.layout)||
          (preview.layout!=='Server'&&(!['Client','Headless'].includes(preview.clientRole)||!preview.clientTarget))||
          (preview.layout!=='Client'&&!preview.serverTarget))throw Error('Cannot verify the selected installation targets. Check Profile Editor.')
        s.sptReview={preview,params,expected:identity()}
        outcome('waiting','Check the installation targets before confirming.')
        return 'Review each target before installing.'
      }
      inventory(result)
      if(op==='Search'){
        s.results=result.forge.items||[]
        s.forgeMarket={items:s.results,more:!!result.forge.more,page:params.page,text:params.query}
        s.release=null;s.selected=null
        s.localCheck=local
        if(local){
          s.tab='Discover';s.searched=true;s.query=params.query
          const expected=local.author||(local.searchName==='SAIN'?'Solarint':['Waypoints','BigBrain'].includes(local.searchName)?'DrakiaXYZ':'')
          const candidates=s.results.filter(m=>expected&&local.searchName&&m.author?.toLowerCase()===expected.toLowerCase()&&
            m.name?.split(/[\s:-]/)[0].toLowerCase()===local.searchName.toLowerCase()&&sourceUrl(m.url))
          if(!s.forgeMarket.more&&candidates.length===1)s.selected=String(candidates[0].id)
        }
      }
      if(op==='Versions'){
        const {versions=[],...metadata}=result.forge
        s.release={modId:params.modId,versions,metadata,back:s.selected,local}
        s.restricted??=new Map()
        for(const release of versions){
          const key=params.modId+':'+release.id
          if(release.restricted&&s.downloads?.some(d=>d.modId+':'+d.versionId===key))s.restricted.set(key,release.reason||'The Forge restricts this release.')
          else s.restricted.delete(key)
        }
        s.selected=null
      }
      if(op==='Download'||op==='Install'){
        s.tab=op==='Download'?'Downloads':'Installed'
        s.release=null
        s.selected=op==='Download'?params.modId+':'+params.versionId:null
        if(op==='Download'){
          try{await readModHistory()}
          catch{
            outcome('partial','The download completed. Refresh Downloads to check recovery status.')
            diagnostic('ERROR','Refresh Downloads to check mod recovery status.')
          }
        }
      }
      return op==='Search'?s.results.length+' results on this page':op==='Versions'?'Choose a compatible release.':result.message
    },'SptMod '+op)
    body.classList.add('sptMods')
    if(s.sptReview){
      const {preview,params,expected}=s.sptReview
      const client=preview.layout!=='Server'
      const back=()=>{s.sptReview=null;s.work=null;draw()}
      body.append(row(btn('Back',back),el('strong','gt-grow','Review '+preview.layout.toLowerCase()+' install · '+p.profile)))
      if(preview.layout!=='Client')body.append(read('Server · '+preview.serverFiles+' files',preview.serverTarget))
      if(client)body.append(read(preview.clientRole+' · '+preview.clientFiles+' files',preview.clientTarget))
      if(preview.clientRole==='Headless'&&client)body.append(el('p','gt-alert','Check that the author supports this plugin on a Fika headless client.'))
      if(preview.layout==='Mixed')body.append(el('p','gt-talk','Downloads keeps separate server and client backups. To undo the whole install, restore both before restarting.'))
      if(preview.versionWarning)body.append(el('p','gt-alert',preview.versionWarning))
      body.append(el('div','gt-talk','Mods can run code. Close all affected processes and verify the author and dependencies. Restart after installation.'),
        row(btn('Cancel',back),btn(client?'Install including '+preview.clientRole:'Install',()=>{
          if(expected!==identity()||!stopped()){back();return note('Status changed. Review installation targets again.',true)}
          s.sptReview=null
          request('Install',{...params,previewToken:preview.token,confirmClient:client})
        },'primary',stopped())))
      return
    }
    s.tab??='Installed'
    view.tabs(body,s.tab,tab=>{
      if(tab===s.tab)return
      s.tab=tab;s.selected=null;s.release=null;s.localCheck=null
      draw()
      if(tab==='Discover'&&!s.searched)find()
      if(tab==='Downloads')loadModHistory()
    })
    if(!s.initialized){
      s.initialized=true
      queueMicrotask(()=>request('List'))
    }
    const hint=text=>body.append(el('p','gt-talk',text))
    const catalog=(rows,title,empty,actions,search=true,more)=>view.catalog(body,{
      rows,selected:s.selected,onSelect:item=>{s.selected=item.id},empty,gameId:'spt',
      provider:s.tab==='Installed'?'Local server':'The Forge',actions,title,search,more
    })
    const downloads=s.downloads||[]
    const find=(page=1,query=(s.query||'').trim())=>{
      s.searched=true
      request('Search',{query,page},s.localCheck)
    }
    let search
    if(s.tab==='Discover'){
      search=input('Search SPT mods',s.query||'','search')
      search.maxLength=100
      search.oninput=()=>s.query=search.value
      search.onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing)find()}
      body.append(row(search,btn('Search',()=>find(),'primary'),btn('sp-mod.com',()=>request('Website'))))
    }
    if(s.release){
      const {modId,versions,back,metadata,local}=s.release
      const project=(s.results||[]).find(m=>String(m.id)===String(modId))||downloads.find(d=>String(d.modId)===String(modId))
      body.append(row(btn('Back',()=>{s.release=null;s.selected=back;draw()}),el('strong','',metadata.name||project?.name||'Forge project '+modId)))
      if(local)hint([local.scope+' · '+local.folder+' · Installed '+(local.version||'version unknown')+'.',local.review,'Verify the project and author. Version comparisons do not establish compatibility.'].filter(Boolean).join(' '))
      hint('Check SPT compatibility and dependencies on The Forge. ECC previews one server mod, one BepInEx plugin or both together. Prepatchers and unmarked DLLs need manual review.')
      const rows=versions.map(v=>{
        const saved=downloads.some(d=>!d.restricted&&d.name!=='Missing download receipt'&&String(d.modId)===String(modId)&&String(d.versionId)===String(v.id))
        return {id:String(v.id),name:'Version '+(v.version||v.id),game:'SPT',version:v.version,providerProjectId:modId,providerFileId:v.id,providerMeta:true,
          source:sourceUrl(metadata.url||project?.url),author:metadata.author||project?.author,category:metadata.category||project?.category,
          thumbnail:metadata.thumbnail||project?.thumbnail,downloads:v.downloads??metadata.downloads,
          description:[metadata.description||project?.description||project?.summary,v.description].filter(Boolean).join('\n\n'),
          required:v.required,fika:v.fika||'Unknown',restricted:v.restricted,bytes:v.bytes,
          guidance:v.restricted?v.reason||'The Forge restricts this release. Review the publisher instructions.':'',
          loader:v.spt,status:v.restricted?'Restricted':saved?'Downloaded':local?compareVersion(local.version,v.version):'Available',saved}
      })
      return catalog(rows,'Releases','No releases available for this listing.',v=>
        row(btn(v.saved?'Downloaded':'Download',()=>request('Download',{modId,versionId:v.id}),'primary',!v.saved&&!v.restricted),copySource(v.source)))
    }
    if(s.tab==='Discover'){
      if(s.localCheck)hint('Comparing '+s.localCheck.folder+' · '+(s.localCheck.version||'version unknown')+'. Select the matching author and project to compare releases.')
      const market=s.forgeMarket
      return discoveryPages(search,market,()=>s.tab==='Discover'&&s.forgeMarket===market&&!s.release,
        async page=>(await window.toolRequest('game',p,{operation:'SptMod',op:'Search',query:market.text,page})).result.forge,
        m=>({id:String(m.id),providerProjectId:m.id,name:m.name,game:'SPT',description:m.description||m.summary,
          providerMeta:true,thumbnail:m.thumbnail,source:sourceUrl(m.url),author:m.author,category:m.category,downloads:m.downloads}),
        (rows,more)=>catalog(rows,'The Forge',market?'No matching mods. Try another name.':'Search The Forge to browse SPT mods.',
          m=>row(btn('Releases',()=>request('Versions',{modId:m.id},s.localCheck),'primary'),copySource(m.source)),'filters',more))
    }
    body.append(row(el('strong','gt-grow',s.tab==='Installed'?'SPT inventory':s.tab==='Downloads'?'Downloaded packages':'Saved Forge projects'),
      btn('Refresh',()=>request('List')),s.tab==='Installed'&&link('Profile Editor')))
    const installed=(s.installed||[]).map(item=>{
      const components=(item.components||[]).map(c=>[c.file,c.product,c.version||'version unknown',c.origin,c.author].filter(Boolean).join(' · '))
      return {...item,id:item.scope+':'+(item.enabled?'active:':'disabled:')+item.folder,
        name:item.folder,game:'SPT',providerProjectId:item.projectId,category:item.scope,side:item.scope,bytes:item.size,providerMeta:!!item.source,source:sourceUrl(item.source),
        confidence:item.receiptVerified?'Verified receipt and entry points':item.projectId?'Project link only':'Unverified local file',
        description:[item.target,item.warning,item.review,item.receiptVerified&&('Forge project '+item.projectId+' · Receipt and entry points verified'),item.versionSource&&('Version from '+item.versionSource),...components].filter(Boolean).join('\n'),
        status:item.enabled?'Enabled':'Disabled'}
    })
    const checkInstalled=item=>{
      if(item.protected||item.partial)return
      const query=item.searchName||item.folder.replace(/\.dll$/i,'').slice(0,100)
      if(/^[1-9]\d{0,9}$/.test(item.projectId)&&(item.receiptVerified===true||item.source?.startsWith('https://sp-mod.com/mod/'+item.projectId+'/'))){
        return btn('Check releases',()=>request('Versions',{modId:item.projectId},item),'primary')
      }
      return btn('Find on Forge',()=>request('Search',{query,page:1},item),'primary')
    }
    if(s.tab==='Updates'){
      hint('Compare installed versions and saved downloads. Find on Forge searches by mod name. Confirm the project before choosing a release. Existing files stay protected.')
      const projects=new Map()
      for(const d of downloads){
        const id=String(d.modId)
        if(!/^[1-9][0-9]{0,9}$/.test(id)||!d.versionId||d.restricted||d.name==='Missing download receipt')continue
        if(!projects.has(id))projects.set(id,{id,name:d.name||'Mod '+id,game:'SPT',status:'Downloaded',versions:[]})
        projects.get(id).versions.push(d.version||d.versionId)
      }
      const rows=installed.filter(item=>!item.protected&&!item.partial)
      rows.push(...Array.from(projects.values(),m=>({...m,version:m.versions.join(', ')})))
      return catalog(rows,'Updates','No installed mods or saved Forge releases to check.',
        m=>m.folder?row(checkInstalled(m),copySource(m.source)):btn('Check releases',()=>request('Versions',{modId:m.id}),'primary'))
    }
    if(!stopped())hint('Stop SPT before changing installed mods.')
    if(s.tab==='Downloads'){
      modHistory()
      const rows=downloads.map(d=>({id:d.modId+':'+d.versionId,name:d.name||'Mod '+d.modId,version:d.version||d.versionId,
        guidance:s.restricted?.get(d.modId+':'+d.versionId)||(d.name==='Missing download receipt'?'Receipt missing or inconsistent. Download the verified release again.':d.restricted?d.reason||'The Forge restricts this release.':''),
        loader:d.spt,game:'SPT',bytes:d.bytes,status:d.restricted||d.name==='Missing download receipt'?'Review required':'Downloaded',modId:d.modId,versionId:d.versionId}))
      return catalog(rows,'Downloads','Download a release from The Forge to install it here.',d=>
        btn('Install',()=>request('PreviewInstall',{modId:d.modId,versionId:d.versionId}),'primary',stopped()&&!!d.modId&&!!d.versionId&&!d.guidance))
    }
    hint('SPT '+(s.sptInfo?.serverVersion||'version unavailable')+' · Check installation targets in Profile Editor. Restart affected processes after changes.')
    catalog(installed,'Installed',s.installed?'No mods found. Browse The Forge to add one.':'Refresh to read installed mods.',item=>{
      const op=item.enabled?'Disable':'Enable'
      return row(btn(op,()=>confirm(op+' '+item.name+' for '+p.profile+' · '+item.scope+' on next start?',op,()=>request(op,{folder:item.name,scope:item.scope})),'',stopped()&&item.canToggle===true),
        checkInstalled(item),copySource(item.source))
    })
  }
  function scopedTools(){
    const {online,inspect}=lan.overview
    const manager=lan.owner&&lan.app!=='checks'&&inspect
    if(manager)inspectView()
    if(p.id==='pw'&&lan.app==='tools')launchEditor()
    const facts=op=>run('Check '+op,async()=>{
      s.facts=(await lan.request(op)).facts
    })
    body.append(row(btn('Verify profile',()=>facts('verify')),
      lan.owner&&inspect&&!manager&&btn('Game inventory',()=>facts('inspect'))))
    if(lan.owner){
      if(['pz','hy'].includes(p.id)&&p.lan?.configRevision){
        const empty=p.id==='pz'
        const phone=(op,args)=>run('Check request',async()=>{
          s.phone=await lan.phone(op,args)
        })
        body.append(row(btn(empty?'Stop when empty':'Update Hytale offline',()=>phone('review',{
          mode:empty?'empty':'update',revision:p.lan.configRevision
        }),'',empty?online:!online),btn('Check request result',()=>phone('result')),
          s.phone?.state==='waiting'&&btn('Cancel pending request',()=>phone('cancel',{id:s.phone.id}))))
        if(s.phone)body.append(el('p','gt-talk',s.phone.message))
      }
    }
    if(s.facts)body.append(el('pre','gt-code gt-log',s.facts.join('\n')))
    if(lan.owner&&!manager)transportChecks()
  }
  function scopedTool(){
    if(lan.app==='launcher')return launchEditor()
    if(lan.app==='mods')return scopedMods()
    const refresh=()=>run('Refresh server',async()=>{
      s.process=identity()
      await lan.request('overview')
      s.facts=null;s.checks=new Map()
    })
    if(!lan.overview){
      body.append(btn('Refresh',refresh,'',!s.busy,'refresh'))
      if(!s.started){s.started=true;queueMicrotask(refresh)}
      return
    }
    if(lan.app==='players'){
      players()
      if(!s.queried&&active()){s.queried=true;queueMicrotask(refreshPlayers)}
    }else if(name==='Telnet Console')telnetConsole()
    else if(lan.app==='commands'){
      if(lan.chat)body.append(group('gt-tabs',...['Commands','Chat'].map((tab,i)=>
        btn(tab,()=>{s.chat=!!i;draw()},!!s.chat===!!i?'on':''))))
      if(s.chat)composer()
      else commands()
    }else if(lan.app==='chat')composer()
    else if(commandApps[name]&&lan.app!=='checks')commands()
    else scopedTools()
    body.append(btn('Refresh server',refresh,'',!s.busy,'refresh'))
  }
  // The browser receives opaque selections tied to one account, profile and inventory.
  // Never retain a write target after a confirmed request, even on timeout.
  function scopedMods(){
    body.dataset.game=p.id
    const hy=p.id==='hy',pz=p.id==='pz',spt=p.id==='spt'
    const mc=p.id==='mc'
    const provider=hy||mc?'CurseForge':pz?'Steam Workshop':spt?'The Forge':'Minecraft'
    const views=['Installed','Discover','Downloads','Updates']
    const inventory=s.inventory
    const action=(op,label,fn,enabled=true)=>{
      const button=btn(label,fn,'',enabled,op==='list'?'refresh':undefined)
      button.dataset.modAction=op
      return button
    }
    const usesHistory=tab=>!pz&&(tab==='Downloads'||!spt&&tab==='Updates')
    const readHistory=async(page=1)=>{
      s.journal=s.modHistory=null
      s.journal=await lan.mods('details',{version:s.inventory.version,section:s.modTab,page})
      if(s.modTab==='Downloads')s.modHistory=s.journal.items
    }
    const refreshHistory=page=>run('Read mod history',()=>readHistory(page))
    const load=async()=>{
      s.market=s.project=s.target=s.inventory=null
      const data=await lan.mods('list',{page:1})
      let page=1,more=data.more
      while(more){
        const next=await lan.mods('list',{page:++page,version:data.version})
        if(next.version!==data.version||next.page!==page||(!next.items.length&&!next.downloads?.length))
          throw Error('The inventory changed. Refresh installed mods to try again.')
        data.items.push(...next.items)
        if(next.downloads?.length)data.downloads.push(...next.downloads)
        more=next.more
      }
      data.more=false
      s.inventory=data
      if(!data.editionMods&&usesHistory(s.modTab))await readHistory()
    }
    const list=()=>run('Refresh installed',load)
    const pages=(data,go)=>data&&(data.page>1||data.more)&&row(
      btn('Previous',()=>go(data.page-1),'',data.page>1),el('span','gt-talk','Page '+data.page),
      btn('Next',()=>go(data.page+1),'',!!data.more))
    const change=(op,args,question)=>fileRun('Review mod change',async()=>{
      if(!inventory.editable)return outcome('stale','Refresh the inventory and check your current permissions.')
      stage('waiting','Review this change before sending it to the host.')
      if(!await lan.review(question)){
        s.reopenDetails=body.querySelector('.mv-open')!=null
        return outcome('interrupted','Review cancelled. No change was sent.')
      }
      stage('pending','Waiting for the host to confirm the mod change.')
      s.market=s.project=s.target=s.inventory=null
      const result=await lan.mods(op,{version:inventory.version,...args,confirmed:true})
      if(result.failed)outcome('partial','Some projects could not be checked. Review linked projects.')
      s.modTab=op==='download'?'Downloads':op==='check'?'Updates':'Installed'
      try{await load()}
      catch{
        outcome('partial','The host replied. Refresh to reload the inventory before another change.')
        throw Error('Change applied. Refresh to reload the list.')
      }
      return result.failed?result.failed+' project checks failed. Review linked projects.':'Change applied.'
    })
    if(inventory?.editionMods||['bed','ase','asa'].includes(p.setup.editionId)){
      body.append(row(action('list','Refresh installed',list)))
      if(inventory)editionInventory(inventory.editionMods,inventory.items)
      else if(!s.started){s.started=true;queueMicrotask(()=>list())}
      return
    }
    s.modTab??='Installed'
    window.eccModView.tabs(body,s.modTab,tab=>{
      s.modTab=tab;s.project=s.journal=s.modHistory=null
      draw()
      if(inventory&&usesHistory(tab))refreshHistory()
    },views)
    body.append(row(action('list','Refresh installed',list),
      inventory&&el('small','gt-talk',inventory.editable?'Installed · '+inventory.total:'Read-only inventory · '+inventory.total)))
    if(!inventory){
      if(!s.started){s.started=true;queueMicrotask(()=>list())}
      return
    }
    const {version,editable}=inventory
    if(s.modTab==='Installed')body.append(el('small','gt-talk',hy?
      'Local JAR imports require file access on the server PC. Use Updates here for linked releases.':pz?
      'Workshop changes download through Steam at startup. Review local files and imports on the server PC.':spt?
      'Use Downloads here. Review bundle contents, client files and installation on the server PC.':
      'Use Discover for individual mods. Use Update modpack for a detected server pack.'))
    function searchPack(text,page=1){
      run('Search server packs',async()=>{
        s.modTab='Discover';s.packMode=true;s.query=text;s.project=s.market=null
        s.market={...await lan.mods('search',{version,query:text,page,packs:true}),text}
      })
    }
    if(p.id==='mc'&&inventory.pack){
      const m=inventory.pack
      body.append(el('div','mv-guidance',['Protected pack',m.name,m.release,m.inferred&&'Inferred from folder',
        m.minecraft&&'Minecraft '+m.minecraft,m.loader,m.loaderVersion,
        m.conflict?'Conflicting metadata. Verify manually.':m.projectId&&m.fileId&&('CurseForge project '+m.projectId+' · File '+m.fileId),
        !inventory.stageAllowed&&!m.conflict&&'Stop the server and refresh before applying updates.'].filter(Boolean).join(' · ')))
      if(s.modTab!=='Discover')body.append(btn('Update modpack',()=>searchPack(String(m.projectId||m.name||'')),'primary',!m.conflict))
    }
    const details=args=>run('Read listing',async()=>{
      s.project=null
      s.project=await lan.mods('details',{version,...args})
      s.modTab='Discover'
    })
    const updates=s.modTab==='Updates'
    if(pz&&(updates||s.modTab==='Downloads')){
      const linked=new Map()
      for(const m of inventory.items)if(m.workshopId&&(updates||m.subscribed&&!m.installed))linked.set(m.workshopId,m)
      body.append(el('p','gt-talk','Steam retrieves subscribed files on the next Steam-enabled start. Import local files on the server PC.'))
      return modCatalog(Array.from(linked,([id,m])=>({id,name:m.name,description:'Workshop '+id,
        status:updates?'Check release':'Pending download'})),provider,updates?'No linked Workshop items on this page.':'No pending downloads on this page.',
        m=>action('details','View details',()=>details({workshopId:m.id})))
    }
    if(usesHistory(s.modTab)){
      if(!updates)modHistory(()=>refreshHistory())
      else body.append(row(btn('Refresh history',()=>refreshHistory()),el('small','gt-talk',s.journal?
        'Review managed releases and file compatibility on the server PC.':'Refresh to verify managed projects.')))
      if(s.journal&&(s.journal.more||s.journal.page>1))body.append(row(el('small','gt-talk','History'),pages(s.journal,refreshHistory)))
      if(!updates&&!spt)return
    }
    if(s.modTab==='Downloads'){
      const files=inventory.downloads.map(d=>({...d,id:d.modId+':'+d.versionId,version:d.release,loader:d.spt,
        status:d.restricted?'Review required':'Downloaded',
        guidance:d.restricted?d.reason||'Check the download receipt on the server PC.':'Preview and install this release on the server PC.'}))
      return modCatalog(files,provider,'No downloaded releases on this page.')
    }
    if(s.modTab==='Discover'){
      const query=input('Search '+provider,s.query||'','search')
      query.maxLength=100
      query.oninput=()=>{s.query=query.value}
      const search=(page=1,text=query.value.trim())=>{
        if(mc&&s.packMode)return searchPack(text,page)
        if(pz&&/^[1-9]\d{0,19}$/.test(text))return details({workshopId:text})
        run('Search '+provider,async()=>{
          s.market=s.project=null
          s.market={...await lan.mods('search',{version,query:text,page,...(hy?{catalog:true}:{})}),text}
        })
      }
      query.onkeydown=e=>{if(e.key==='Enter'&&!e.repeat&&!e.isComposing)search()}
      const opening=!s.market&&!s.project&&!s.busy&&s.browseVersion!==version
      if(opening){
        queueMicrotask(()=>{
          if(!query.isConnected||s.busy||s.modTab!=='Discover'||s.inventory!==inventory)return
          s.browseVersion=version
          search()
        })
      }
      const project=s.project
      if(mc&&s.packMode&&project){
        body.append(el('small','gt-talk','Update this server downloads a temporary copy for review. Confirm to download again, back up and apply.'),row(btn('Back to packs',()=>{s.project=null;draw()}),el('strong','',project.name)),
          el('p','gt-talk',project.comparison||'Check the project and version against your installed pack.'))
        return modCatalog(project.items,provider,'No dedicated server archives found.',v=>
          btn('Update this server',()=>fileRun('Update Minecraft modpack',async()=>{
            const plan=await lan.mods('details',{version,section:'ServerPack',key:v.key})
            if(plan.blocked)throw Error(plan.reason)
            stage('waiting','Review the server pack and backup before confirming.')
            if(!await lan.review(project.name+' · '+v.name+' · File '+v.id+'\n'+packWarning(plan,plan.project)))return outcome('interrupted','Review cancelled. No update was sent.')
            stage('pending','Waiting for the host to confirm installation.')
            s.inventory=s.project=s.market=null;s.packMode=false;s.modTab='Installed'
            const result=await lan.mods('install',{version,section:'ServerPack',key:plan.key,confirmed:true})
            if(!result.updated)throw Error('Update unconfirmed. Review Downloads before retrying.')
            try{await load(1)}
            catch{outcome('partial','The pack was updated. Refresh before starting the server.');throw Error('Refresh to reload the installed pack.')}
            return 'Modpack updated. Check Downloads for the backup and start the server when ready.'
          }),'primary',v.available))
      }
      if(project){
        body.append(row(btn('Back',()=>{s.project=null;draw()}),el('strong','gt-grow',project.name)))
        if(spt){
          const releases=project.releases.map(v=>({...v,id:v.versionId,providerProjectId:project.modId,providerFileId:v.versionId,version:v.release,loader:v.spt,name:project.name,
            status:v.restricted?'Restricted':'Available',guidance:v.restricted?v.reason||'Publisher restrictions prevent this download.':'Download only. Review and install on the server PC.'}))
          return modCatalog(releases,provider,'No releases available.',v=>editable&&action('download','Download',()=>
            change('download',{key:v.key},'Download '+project.name+' '+v.release+'? Preview and install on the server PC.'),!v.restricted))
        }
        if(project.updated)body.append(read('Workshop release',new Date(project.updated*1000).toLocaleString()))
        for(const warning of project.warnings)body.append(el('p','gt-alert',warning))
        if(project.missing.length)body.append(el('p','gt-alert','Missing subscriptions · '+project.missing.join(', ')))
        const choices=project.ids.map(id=>{
          const box=input(id,id,'checkbox')
          box.checked=project.ids.length===1
          box.disabled=!editable
          body.append(field(id,box))
          return box
        })
        if(!choices.length)body.append(el('p','gt-talk','No mod IDs available.'))
        if(editable)body.append(action('install','Install',()=>{
          const ids=choices.filter(box=>box.checked).map(box=>box.value)
          if(!ids.length)return note('Choose at least one mod ID.',true)
          change('install',{key:project.key,ids},'Subscribe to '+project.name+' ('+project.workshopId+') and enable '+ids.join(', ')+
            '? Steam downloads files on the next start. Only install trusted code.')
        },!!choices.length&&!project.missing.length))
        return
      }
      if(hy&&editable){
        const targets=inventory.items.filter(m=>m.canToggle)
        const local=select('Installed mod',[],'')
        local.append(new Option('Choose installed mod',''))
        for(const m of targets)local.append(new Option(m.name,m.key))
        local.value=s.target||''
        local.onchange=()=>{s.target=local.value;draw()}
        body.append(field('Installed mod',local))
      }
      body.append(row(query,action('search','Search',()=>search()),btn('Browse all',()=>{s.query=query.value='';search()})))
      if(!s.market)return body.append(el('p','gt-talk',s.busy||opening?'Loading '+provider+'…':'Catalog unavailable. Select Browse all to retry.'))
      if(s.market.needsKey)return body.append(el('p','gt-talk','Set up the CurseForge API key on the server PC, then select Browse all.'))
      const market=s.market,packs=!!s.packMode
      const browse=(projectRow,actions)=>discoveryPages(query,market,
        ()=>s.market===market&&s.inventory===inventory&&s.modTab==='Discover'&&!s.project&&packs===!!s.packMode,
        page=>lan.mods('search',{version,query:market.text,page,...(packs?{packs:true}:hy?{catalog:true}:{})}),projectRow,
        (rows,more)=>modCatalog(rows,provider,'No matches.',actions,mc?true:'filters',more))
      if(mc){
        if(inventory.pack)body.append(btn(s.packMode?'Browse individual mods':'Browse server packs',()=>{
          s.packMode=!s.packMode;s.query='';s.market=s.project=null;s.browseVersion=null;draw()
        }))
        body.append(el('p','gt-talk',s.packMode?'Select the publisher’s project. Update this server downloads the ZIP for review before a second download and installation on confirmation.':'Review individual mod installations on the server PC.'))
        return browse(m=>({...m,providerProjectId:m.id,status:'Project '+m.id,providerMeta:true}),s.packMode?
          m=>btn('Review releases',()=>run('Compare server releases',async()=>{
            s.project={...await lan.mods('details',{version,section:'ServerPack',listing:m.key}),name:m.name}
          }),'primary'):undefined)
      }
      return browse(m=>({...m,id:String(m.id),providerProjectId:m.id,status:provider}),m=>{
        if(!hy)return action('details',spt?'Versions':'Details',()=>details({listing:m.key}))
        const target=inventory.items.find(file=>file.key===s.target&&file.canToggle)
        return editable&&action('link','Link project',()=>change('link',{key:target.key,listing:m.key},
          'Replace the update source for '+target.name+' with '+m.name+' ('+m.id+')? Future updates use this project.'),!!target)
      })
    }
    if(updates&&hy&&editable)body.append(action('check','Check for updates',()=>change('check',{},
      'Check all linked projects and save updated CurseForge metadata?')))
    const rows=inventory.items.filter(m=>!updates||spt||m.projectId).map((m,i)=>({
      ...m,id:[m.scope,m.name,m.modId,i].join('|'),searchName:m.name,name:m.scope?m.scope+' · '+m.name:m.name,version:m.release,
      providerProjectId:m.forgeId||m.projectId,providerFileId:mc?m.fileId:null,side:m.scope||m.side,
      status:pz&&!m.installed?'Missing':m.enabled?'Enabled':'Disabled',
      confidence:spt?(m.receiptVerified?'Verified receipt and entry points':m.forgeId?'Project link only':'Unverified local file'):undefined,
      description:spt?[m.forgeId&&('Forge project '+m.forgeId+(m.receiptVerified?' · Receipt and entry points verified':'')),m.review,
        ...((m.components||[]).map(c=>[c.product,c.version].filter(Boolean).join(' ')))].filter(Boolean).join(' · '):
        pz?[m.modId,m.workshopId,m.installed?'Installed':'Missing',m.subscribed?'Subscribed':'',m.description].filter(Boolean).join(' · '):
        mc?m.description||m.origin:m.projectId?'Project '+m.projectId+' · '+(m.failed?'Check failed':m.current?'Current':'Review update'):'',
      guidance:spt&&m.scope!=='Server'?'Review client and headless changes on the server PC.':
        mc?'Read only · Review local file actions on the server PC.':''
    }))
    if(updates&&spt){
      for(const d of inventory.downloads)if(d.listing)rows.push({...d,id:d.listing,status:'Downloaded',version:d.release})
      return modCatalog(rows,provider,'No installed or downloaded releases on this page.',m=>
        m.listing||m.forgeId?action('details','Check releases',()=>details({listing:m.listing||m.key})):
          action('discover','Find on Forge',()=>{s.query=m.searchName.slice(0,100);s.market=s.project=s.browseVersion=null;s.modTab='Discover';draw()}))
    }
    if(updates)for(const item of s.journal?.items||[])rows.push({id:'managed:'+item.id,name:item.name,
      category:'Managed',providerProjectId:item.id,providerFileId:item.fileId,status:'Project '+item.id,version:item.fileId?'File '+item.fileId:'',managedId:item.id})
    modCatalog(rows,provider,updates?'No linked projects on this page.':'No installed mods on this page.',m=>{
      if(m.managedId)return action('discover','Find project',()=>{s.query=m.managedId;s.market=s.target=s.project=s.browseVersion=null;s.packMode=false;s.modTab='Discover';draw()})
      if(!editable||!m.canToggle)return
      const op=m.enabled?'disable':'enable',label=m.enabled?'Disable':'Enable'
      return row(!updates&&action(op,label,()=>change(op,{key:m.key},label+' '+m.name+' on the next start?'+
        (pz&&m.workshopId?(m.enabled?' Keep the Workshop subscription.':' Include Workshop item '+m.workshopId+'.'):''))),
        hy&&!updates&&action('discover','Link project',()=>{s.target=m.key;s.project=s.browseVersion=null;s.modTab='Discover';draw()}),
        hy&&m.projectId&&!m.failed&&!m.current&&action('update','Update',()=>change('update',{key:m.key},
          'Update '+m.name+' from project '+m.projectId+'? Only install trusted code.')))
    })
  }
  // Inventory keys are short-lived selections bound to the saved profile and
  // local bytes. A browser only receives a redacted, read-only projection.
  function existingFiles(){
    const edition=p.setup.editionId,refs=['bed','ase','asa'].includes(edition)
    const labels={Adopt:'Manage selected',Disable:'Disable',Enable:'Enable',Remove:'Remove',Restore:'Restore'}
    const state=s.localFiles??={selected:new Set(),filter:'',group:'',limit:60}
    const editorBusy=()=>!!p.editor?.saving||Object.values(p.editor?.drafts||{}).some(v=>v&&Object.keys(v).length)
    const ready=()=>!lan&&stopped()&&!p.launcherPending&&!s.busy&&!editorBusy()&&state.revision===p.setup.revision
    const load=async()=>{
      const revision=p.setup.revision
      state.selected.clear()
      state.data=null
      state.limit=60
      let data
      if(lan){
        data=await lan.mods('list',{section:'Existing',page:1})
        for(let page=2;data.more;page++){
          const next=await lan.mods('list',{section:'Existing',page,version:data.version})
          if(next.version!==data.version||next.page!==page||!next.items?.length||page>1000)throw Error('The inventory changed. Refresh the list.')
          data.items.push(...next.items)
          data.more=next.more
        }
      }else data=(await fileRequest({operation:'LocalMods',op:'List'})).result
      if(revision!==p.setup.revision||!Array.isArray(data.items)||!lan&&data.profileRevision!==revision)
        throw Error('The profile changed. Refresh existing files.')
      state.revision=revision
      state.data=data
    }
    const refresh=()=>fileRun('Read existing mods',load,'LocalMods List')
    const top=row(el('strong','gt-grow',p.profile+' · Existing files'),btn('Refresh',refresh,'',!s.busy,'refresh'))
    if(name!=='Existing mods')top.append(btn('Back to mods',()=>{
      s.existing=false
      s.localFiles=null
      s.inspected=s.inventory=null
      s.started=false
      draw()
    }))
    body.append(top)
    if(!state.started){
      state.started=true
      queueMicrotask(()=>{if(s.paint===draw&&s.localFiles===state&&!s.busy)refresh()})
    }
    const data=state.data
    if(!data)return
    if(state.revision!==p.setup.revision){
      state.selected.clear()
      return body.append(el('div','gt-alert','The saved profile changed. Refresh existing files.'))
    }
    const info=lan?'Read-only browser view. Manage existing files in ECC on the server PC.':
      edition==='asa'?'Changes affect the saved Ascended launch list. Mod files stay in place.':
      refs?'Manage selected references first. Disable before removal. Shared mod files stay in place.':
      'Manage selected saves a local recovery copy. It does not verify the publisher or release. Check dependencies before restarting.'
    body.append(el('div','mv-guidance',info))
    if(!lan&&data.message)body.append(el('div','gt-talk',data.message))
    if(!lan&&data.issues?.length)body.append(el('div','gt-alert',data.issues.join(' ')))
    const rows=data.items
    if(!rows.length)return body.append(el('p','gt-talk','No recognized existing files in this installation. Check the server folder and loader.'))
    if(!lan&&!ready()&&!s.busy)body.append(el('div','gt-alert','Stop the server and finish pending profile changes before managing files.'))
    const groups=[...new Set(rows.map(x=>x.group))]
    if(!groups.includes(state.group))state.group=''
    const filter=input('Filter existing files',state.filter,'search')
    const groupFilter=select('File group',['All groups',...groups],state.group||'All groups')
    const list=el('div','gt-local-files'),actions=row(),count=el('small','gt-talk')
    const visible=()=>rows.filter(x=>(!state.group||x.group===state.group)&&
      [x.name,x.group,x.category,x.status].join(' ').toLowerCase().includes(state.filter.trim().toLowerCase()))
    const eligible=x=>Object.keys(labels).some(op=>x['can'+op]===true)
    function review(op,chosen){
      if(!ready()||!chosen.length)return
      const keys=chosen.map(x=>x.key)
      const title=op==='Adopt'?'Manage selected':op
      const reason=edition==='asa'?'ECC will change only the saved mod IDs in the launcher. Review the order before starting.':
        refs?'Changes affect local references only. Removing an entry keeps shared files. Restored references start disabled.':
        op==='Adopt'?'Keep the active files in place and save verified recovery copies under ECC-Local-Mods.':
        op==='Remove'?'Move the selected files into recovery storage. Restore will return them to their previous state.':
        'ECC will verify the saved recovery copies and current files before moving anything.'
      confirm(title+' · '+p.profile+'\n'+reason+'\nCheck dependencies and player requirements before restarting.\n\n'+
        chosen.map(x=>x.group+' · '+x.name+' · '+x.status).join('\n'),op==='Adopt'?'Back up and manage':title+' selected',()=>{
        if(!ready()||state.data!==data){draw();return note('The profile or inventory changed. Refresh and review again.',true)}
        fileRun(title+' existing mods',async()=>{
          state.selected.clear()
          state.data=null
          if(edition==='asa'){
            const editor=p.editor
            if(editor)editor.saving=true
            try{
              const next=await window.updateStoredProfile(p,{ascendedMods:{op,keys,confirmed:true}})
              p.setup=next
              if(editor?.s)editor.s.args=next.args
            }finally{if(editor)editor.saving=false}
            try{await load()}catch{
              return outcome('partial','Launch list saved. Refresh existing files before making another change.')
            }
            return 'Updated the saved Ascended mod list. Verify it on the next start.'
          }
          const {result}=await fileRequest({operation:'LocalMods',op,keys,confirmed:true})
          if(state.revision!==p.setup.revision||result.profileRevision!==state.revision||!Array.isArray(result.items)){
            outcome('interrupted','Refresh existing files and check the last change before retrying.')
            return 'The profile or inventory changed.'
          }
          state.data=result
          return result.message
        },'LocalMods '+op)
      })
    }
    function buttons(){
      const chosen=rows.filter(x=>state.selected.has(x.key))
      count.textContent=visible().length+' of '+rows.length+' entries'+(lan?'':' · '+chosen.length+' selected')
      if(lan)return
      const valid=ready()&&chosen.length>0&&chosen.length<=512&&(!refs||new Set(chosen.map(x=>x.group)).size===1)
      actions.replaceChildren(...Object.entries(labels).map(([op,label])=>btn(label,()=>review(op,chosen),
        op==='Adopt'?'primary':'',valid&&chosen.every(x=>x['can'+op]===true))))
      if(chosen.length>512)actions.append(el('small','gt-talk','Select up to 512 entries.'))
      else if(refs&&chosen.length&&!valid&&ready())actions.append(el('small','gt-talk','Choose one group at a time.'))
      else if(valid&&!Object.keys(labels).some(op=>chosen.every(x=>x['can'+op]===true)))
        actions.append(el('small','gt-talk','Select entries with the same management state.'))
    }
    function render(){
      const matching=visible()
      list.replaceChildren()
      for(const x of matching.slice(0,state.limit)){
        const line=el('label','gt-row'),check=input('Select '+x.name,'','checkbox')
        if(!lan){
          check.disabled=!eligible(x)||s.busy
          check.checked=state.selected.has(x.key)
          check.onchange=()=>{if(check.checked)state.selected.add(x.key);else state.selected.delete(x.key);buttons()}
          line.append(check)
        }
        line.append(el('strong','gt-grow',x.name),el('small','',[
          x.group,x.status,x.managed?'Managed by ECC':'Local',!lan&&!eligible(x)?'Read only':'',
          x.size>0?Number(x.size).toLocaleString()+' bytes':''].filter(Boolean).join(' · ')))
        list.append(line)
      }
      if(matching.length>state.limit)list.append(btn('Show more',()=>{state.limit+=60;render()}))
      if(!matching.length)list.append(el('p','gt-talk','No matching files.'))
      buttons()
    }
    function reset(){state.selected.clear();state.limit=60;list.scrollTop=0;render()}
    filter.oninput=()=>{state.filter=filter.value;reset()}
    groupFilter.onchange=()=>{state.group=groupFilter.selectedIndex?groupFilter.value:'';reset()}
    body.append(row(filter,groupFilter,!lan&&btn('Select group',()=>{
      const groupName=state.group||visible()[0]?.group
      state.selected=new Set(visible().filter(x=>eligible(x)&&x.group===groupName).map(x=>x.key))
      render()
    }),!lan&&btn('Clear selection',reset),count),list,actions)
    render()
  }
  function telnetConsole(){
    body.append(grid(read('Command protocol',lan?lan.overview.protocols.includes('Telnet')?'Telnet':'Automatic':p.setup.protocol),
      !lan&&read('Command port',p.setup.remote||'Not configured')),
      row(...['listplayers','gettime','saveworld'].map(text=>btn(text,()=>{s.draft=text;draw()}))),link('Server Manager'))
    composer()
  }
  function paintTool(){
    if(s.auth||s.working)return authPanel()
    body.inert=!!s.busy
    body.replaceChildren()
    gameToolBanner(body,p,name,el,group)
    status.textContent=''
    if(s.modPlan){
      showModPlan()
      body.append(status)
      return
    }
    if(name==='Existing mods'||s.existing){
      existingFiles()
      body.append(status)
      return
    }
    if(['Minecraft Mods','SPT Mods','Hytale Mods','Mods & Workshop'].includes(name)){
      body.append(row(btn('Existing files',()=>{s.existing=true;s.localFiles=null;draw()},'',!s.busy)))
    }
    if(lan)scopedTool()
    else if(name==='Server Commands'||commandApps[name])commands()
    else if(name==='Players')players()
    else if(name==='SPT Mods')sptMods()
    else if(name==='Minecraft Mods')inspectView()
    else if(p.id==='mc'||p.id==='pw')launchEditor()
    else if(p.id==='dz')telnetConsole()
    else inspectView()
    if(s.reopenDetails){
      body.querySelector('.mv-catalog')?.classList.add('mv-open')
      s.reopenDetails=false
    }
    body.append(status)
    if(s.busy)note('Waiting for the current operation…')
  }
  body.refreshTool=current=>{
    if(lan){
      if(current!==p||!lan.live||s.busy)return
      if(lan.revision!==p.setup.revision)return draw()
      if(lan.overview&&s.process!==identity()){
        s.process=identity()
        s.queried=false
        s.sessionFacts=null
        lan.overview=null
        s.started=false
        draw()
      }
      return
    }
    if(current===p&&!s.busy&& !['Java & Memory','Palworld Server'].includes(name))draw()
  }
  localAction('Open tool',draw)
}

;globalThis.eccScriptTrace?.('finish','tools.js');
