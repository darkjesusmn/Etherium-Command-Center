'use strict'
;globalThis.eccScriptTrace?.('start','detect.js');

// A directory picker supplies names relative to the parent of the chosen folder.
// Inspect names only. Never open configs, execute a launcher or transmit files.
function detectServer(files){
  const names=new Map()
  let folder=''
  for(const file of files){
    const parts=(file.webkitRelativePath||file.name||'').replaceAll('\\','/').split('/')
    if(parts.some(s=>!s||s==='.'||s==='..'||s.includes(':')))continue
    if(parts.length>1){
      const root=parts.shift()
      if(folder&&folder!==root)return {id:'custom',folder:'',launcher:'',config:''}
      folder=root
    }
    const path=parts.join('/'), name=parts.at(-1).toLowerCase()
    const old=names.get(name)
    // Prefer the active root file to copies in archives or backups.
    if(!old||parts.length<old.depth)names.set(name,{path,depth:parts.length})
  }
  const pick=(...choices)=>{
    for(const name of choices)if(names.has(name))return names.get(name).path
    return ''
  }
  const find=pattern=>{
    let best
    for(const [name,file] of names){
      if(pattern.test(name)&&(!best||file.depth<best.depth))best=file
    }
    return best?.path||''
  }
  const mcJar=find(/^(?:minecraft[_-]server|paper|spigot|purpur|fabric-server-launch|forge-server)(?:[._-][\w.+-]+)?\.jar$/)
  const matches=[
    ['mc',mcJar||pick('server.jar','bedrock_server.exe','server.properties')],
    ['pz',pick('startserver64.bat','startserver32.bat','projectzomboid64.exe','servertest.ini')||find(/_sandboxvars\.lua$/)],
    ['vh',pick('start_headless_server.bat','valheim_server.exe')],
    ['hy',pick('hytaleserver.jar','hytale-downloader-windows-amd64.exe')],
    ['pw',pick('palserver.exe','palserver-win64-shipping.exe','palworldsettings.ini')],
    ['sf',pick('factoryserver.exe','factoryserver-win64-shipping.exe')],
    ['dz',pick('7daystodieserver.exe','startdedicated.bat','serverconfig.xml')],
    ['spt',pick('spt.server.exe','aki.server.exe','spt.server.core.dll')],
    ['terraria',pick('terrariaserver.exe','terrariaserver.bat')],
    ['rust',pick('rustdedicated.exe','start_rust.bat')],
    ['ark',pick('shootergameserver.exe','arkascendedserver.exe','start_ark.bat')]
  ].filter(([,match])=>match)
  const result=(id,launcher,config)=>({id,folder,launcher,config})
  if(matches.length>1)return result('custom','','')
  switch(matches[0]?.[0]){
    case 'mc':return result('mc',pick('start.bat','run.bat','bedrock_server.exe','server.jar')||mcJar,pick('server.properties'))
    case 'pz':{
      const sandbox=find(/_sandboxvars\.lua$/)
      const ini=sandbox.split('/').pop().replace(/_sandboxvars\.lua$/i,'.ini').toLowerCase()
      return result('pz',pick('startserver64.bat','startserver32.bat','projectzomboid64.exe'),pick('servertest.ini',ini))
    }
    case 'vh':return result('vh',pick('start_headless_server.bat','valheim_server.exe'),pick('adminlist.txt'))
    case 'hy':return result('hy',pick('start.bat','hytaleserver.jar'),pick('config.json'))
    case 'pw':return result('pw',pick('palserver.exe','palserver-win64-shipping.exe'),pick('palworldsettings.ini'))
    case 'sf':return result('sf',pick('factoryserver.exe','factoryserver-win64-shipping.exe'),pick('game.ini'))
    case 'dz':return result('dz',pick('startdedicated.bat','7daystodieserver.exe'),pick('serverconfig.xml'))
    case 'spt':return result('spt',pick('spt.server.exe','aki.server.exe'),pick('http.json'))
    case 'terraria':case 'rust':case 'ark':return result(matches[0][0],matches[0][1],'')
    default:return result('custom',pick('start.bat','run.bat','server.exe')||find(/\.(?:exe|bat|cmd|jar|ps1)$/),pick('config.json','server.ini')||find(/\.(?:ini|cfg|toml|json|ya?ml|xml|properties)$/))
  }
}

;globalThis.eccScriptTrace?.('finish','detect.js');
