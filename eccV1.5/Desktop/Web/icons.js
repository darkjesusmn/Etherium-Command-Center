;globalThis.eccScriptTrace?.('start','icons.js');
const paths={
Dashboard:'M3 3h7v7H3zM14 3h7v7h-7zM3 14h7v7H3zM14 14h7v7h-7z',
Performance:'M1 12h5l3-9 5 18 3-9h6',Profiles:'M2 7l10-5 10 5-10 5zM2 12l10 5 10-5M2 17l10 5 10-5',
Operations:'M3 4h4v4H3zM3 15h4v4H3zM11 6h10M11 17h8',
Discord:'M6 3.5h12a4 4 0 0 1 4 4V13a4 4 0 0 1-4 4h-7l-6 4v-4.1A4 4 0 0 1 2 13V7.5a4 4 0 0 1 4-4ZM7 8.5h10M7 12.5h6',
'AI Agents':'M9 5a3 3 0 1 0 6 0a3 3 0 1 0-6 0M2 18a3 3 0 1 0 6 0a3 3 0 1 0-6 0M16 18a3 3 0 1 0 6 0a3 3 0 1 0-6 0M10 8l-4 7M14 8l4 7M8 18h8',
settings:'M10 2h4l1 3 3 1 3-1 2 4-3 3 2 3-2 4-4-1-2 4h-4l-2-4-4 1-2-4 2-3-2-4 2-3 3 1 2-1zM8 12a4 4 0 1 0 8 0a4 4 0 1 0-8 0',
terminal:'M3 5l7 7-7 7M13 19h9',user:'M8 7a4 4 0 1 0 8 0a4 4 0 1 0-8 0M4 21q0-7 8-7t8 7',chart:'M3 20V4M3 20h18M7 15l5-7 4 4 5-7',folder:'M2 5h7l3 3h10v12H2z',play:'M6 3l14 9-14 9z',stop:'M5 5h14v14H5z',refresh:'M21 10a9 9 0 1 0-2 8M21 3v7h-7',file:'M5 2h10l4 4v16H5zM9 11h6M9 16h6',check:'M3 12l6 6L21 5',plus:'M12 3v18M3 12h18',search:'M16 16l6 6M2 10a8 8 0 1 0 16 0a8 8 0 1 0-16 0',cpu:'M5 5h14v14H5zM9 9h6v6H9zM9 2v3M15 2v3M9 19v3M15 19v3M2 9h3M2 15h3M19 9h3M19 15h3',ram:'M2 6h20v12H2zM6 10v4M10 10v4M14 10v4M18 10v4',net:'M6 21V3L2 7M6 3l4 4M18 3v18l-4-4M18 21l4-4',disk:'M2 13l3-9h14l3 9v6H2zM2 13h20M17 16h1',clock:'M2 12a10 10 0 1 0 20 0a10 10 0 1 0-20 0M12 6v6l4 2'}
function ico(n){
  const path=Object.hasOwn(paths,n)?paths[n]:null
  // Sample the first lookup, first fallback and next valid lookup only.
  const stage=path?(ico.sample==='fallback'?'next':'initial'):'fallback'
  const sample=ico.sample!=='next' && stage!==ico.sample && typeof globalThis.eccDiagnostic==='function'
  const started=sample?performance.now():0
  const svg=`<svg class="icon" viewBox="0 0 24 24" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round" stroke-linecap="round" fill="none" aria-hidden="true"><path d="${path||paths.settings}"/></svg>`
  if(sample){
    ico.sample=stage
    const ms=performance.now()-started
    try{
      eccDiagnostic('DEBUG','Icons','Rendered a symbol from the local icon set.')
      eccDiagnostic('CONTEXT','Icons',path?'A named icon is available.':'The requested icon is unavailable. Showing the settings symbol instead.')
      if(!path)eccDiagnostic('ERROR','Icons','Unknown icon. Check the tool icon mapping in icons.js before replacing artwork.')
      eccDiagnostic('PERF','Icons','Icon markup time.',ms)
    }catch{}
  }
  return svg
}
Object.assign(paths,{
  send:'M22 2L2 10l8 4 4 8 8-20ZM10 14L22 2',
  down:'M5 9l7 7 7-7',
  gpu:'M2 6h19v12H2zM5 12a4 4 0 1 0 8 0 4 4 0 0 0-8 0M16 10h2M16 14h2M5 18v2h9v-2',
  people:'M5 8a3 3 0 1 0 6 0 3 3 0 1 0-6 0M1 20q0-7 7-7t7 7zM15 5a3 3 0 1 1 0 6M17 14q6 0 6 6h-5',
  commands:'M3 3h18v7H3zM3 14h18v7H3zM6 6h1m3 0h1M6 17h1m3 0h1',
  code:'M7 6l-6 6 6 6M17 6l6 6-6 6M14 3l-4 18',
  editor:'M3 20v-2q0-5 7-5M6 7a4 4 0 1 0 8 0 4 4 0 0 0-8 0M11 18l8-8 3 3-8 8-4 1z',
  copy:'M8 8h13v13H8zM4 16H3V3h13v1',
  trash:'M3 6h18M9 6V3h6v3M6 6l1 15h10l1-15M10 10v7m4-7v7',
  save:'M4 3h13l4 4v14H3V3zM8 3v6h8V3M8 21v-8h8v8',
  close:'M5 5l14 14M19 5L5 19',maximize:'M4 4h16v16H4z',
  valheim:'M2 3l6 3 4 15 4-15 6-3M5 3l7 12 7-12',
  hytale:'M5 3v18M19 3v18M2 13l20-2',zombie:'M12 4a2 2 0 1 0 4 0 2 2 0 0 0-4 0M12 8l-3 6-6 7M10 14l6 2 1 5M6 8h7l7 4'
})

Object.assign(paths,{
  modSpawn:'M3 8l9-5 9 5-9 5zM3 8v10l9 5 4-2M12 13v10M18 12v8M14 16h8',
  probe:'M2 12h5l3-8 4 16 3-8h5',
  java:'M3 9h15v4a7 7 0 0 1-7 7h-1a7 7 0 0 1-7-7zM18 10h2a3 3 0 0 1 0 6h-3M5 22h13M8 6q-2-1 0-4M13 6q-2-1 0-4',
  globe:'M2 12a10 10 0 1 0 20 0 10 10 0 1 0-20 0M2 12h20M12 2Q2 12 12 22Q22 12 12 2',
  mods:'M2 7l10-5 10 5-10 5zM2 7v11l10 4 10-4V7M12 12v10M7 5l10 5',
  paw:'M6 14q6-10 12 0q6 8-6 6-12 2-6-6ZM6 5l2 2M2 10l1 1M18 5l-2 2M22 10l-1 1',
  fika:'M3 5h18v13H3zM8 22h8M12 18v4M9 12l2 2 5-5',
  car:'M3 11l3-6h12l3 6v7H3zM3 11h18M6 14h2M16 14h2M6 18v2M18 18v2',
  pack:'M4 21V9a8 7 0 0 1 16 0v12zM8 20v-6h8v6M10 7h4',
  tent:'M2 20L14 3M22 20L10 3M2 20h20M8 20l4-7 4 7',
  wrench:'M14 10l6-6a6 6 0 0 1-8 8L5 21l-3-3 8-8a6 6 0 0 1 8-8L12 8z'
})
function gameTools(id,edition){
  const special={
    mc:{'Java & Memory':'java','Minecraft Mods':'mods'},pz:{'Mods & Workshop':'mods'},vh:{'World Manager':'globe'},
    hy:{'Hytale Manager':'hytale'},pw:{'Palworld Server':'paw'},sf:{'Save Manager':'save'},
    dz:{'Telnet Console':'terminal'},spt:{'Fika Headless':'fika','SPT Mods':'mods'}
  }
  const apps={'Server Commands':'commands',Players:'people',...special[id]}
  if(['mc','hy','pz'].includes(id))apps['Item Spawner']='pack'
  if(id==='mc'&&edition==='bed'){
    delete apps['Java & Memory']
    delete apps['Item Spawner']
  }
  if(id==='ark'&&['ase','asa'].includes(edition))apps['Mods & Workshop']='mods'
  if(['pw','vh','dz','sf','terraria','rust'].includes(id))apps['Existing mods']='mods'
  if(id==='pz')Object.assign(apps,{'Vehicle Spawner':'car','Modded Spawner':'modSpawn'})
  if(id==='hy')apps['Hytale Mods']='mods'
  apps['Connection Checks']='probe'
  return apps
}

const block = '<svg class="block" viewBox="0 0 40 40" aria-hidden="true"><rect x="1" y="1" width="38" height="38" rx="9" fill="#0b3035" stroke="#6cdc99" stroke-width="1.6"/><circle cx="28.5" cy="11.5" r="4.5" fill="#ffcd64"/><path fill="#30b88a" d="M12 32 26 16 36 30Q35 33 31 33H12Z"/><path fill="#9be965" d="M4 29 16 8 30 33H9Q5 33 4 29Z"/><path fill="#288359" d="M16 8 30 33H12L19 23Z"/><path fill="#e1ffde" d="M10 18.5 16 8 22 19 16 16Z"/><path fill="#163d37" d="M4 29 12 26 20 30 28 26 36 30Q35 35 30 35H10Q5 35 4 29Z"/></svg>'
Object.assign(paths,{manager:'M3 3h18v8H3zM3 15h8v6H3zM6 7h2M11 7h2M18 14v8M14 18h8M15 15l6 6M15 21l6-6'})
function desktopTools(p){
  const catalog=gameTools(p.id,p.setup?.editionId)
  return {'Server Control':'Profiles','Server Commands':'commands','Server Manager':'manager',
    ...catalog,'Profile Editor':'editor','Config Editor':'code','Log Explorer':'search','Performance':'Performance'}
}
;globalThis.eccScriptTrace?.('finish','icons.js');
