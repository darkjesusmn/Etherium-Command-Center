'use strict'
;globalThis.eccScriptTrace?.('start','detect.js');

// Keep executable matching independent of the selected template. A Custom
// profile or a mismatched game selection can still point at a player client.
const steamServerFiles={
  vh:['Valheim Dedicated Server','start_headless_server.bat or valheim_server.exe',['valheim.exe']],
  dz:['7 Days to Die Dedicated Server','startdedicated.bat or 7DaysToDieServer.exe',['7daystodie.exe','7daystodie_eac.exe','7dlauncher.exe']],
  pw:['Palworld Dedicated Server','PalServer.exe',['palworld.exe','palworld-win64-shipping.exe']],
  sf:['Satisfactory Dedicated Server','FactoryServer.exe',['factorygame.exe','factorygame-win64-shipping.exe','factorygamesteam.exe']],
  pz:['Project Zomboid Dedicated Server','StartServer64.bat',['projectzomboid64.exe','projectzomboid32.exe','projectzomboid.exe']]
}
const otherServerFiles={
  mc:['server.jar or the server pack’s startup script',['minecraftlauncher.exe','minecraft.exe','minecraft.windows.exe','minecraftlauncherbeta.exe']],
  hy:['Server\\HytaleServer.jar or the server startup script',['hytaleclient.exe','hytalelauncher.exe','hytale-launcher.exe']],
  spt:['SPT.Server.exe in your SPT installation',['spt.launcher.exe','aki.launcher.exe','escapefromtarkov.exe','bsglauncher.exe']],
  terraria:['TerrariaServer.exe',['terraria.exe']],
  rust:['RustDedicated.exe',['rustclient.exe','rust.exe']],
  ark:['ShooterGameServer.exe or ArkAscendedServer.exe',['shootergame.exe','arkascended.exe','arkascended_be.exe','shootergame_be.exe']]
}
function clientLaunchProblem(path){
  const file=String(path||'').trim().replace(/^"|"$/g,'').split(/[\\/]/).pop().replace(/[ .]+$/,'')
  const other=Object.values(otherServerFiles).find(([,clients])=>clients.includes(file.toLowerCase()))
  if(other)return file+' opens the player client. Choose '+other[0]+' for the server.'
  const match=Object.values(steamServerFiles).find(([, ,clients])=>clients.includes(file.toLowerCase()))
  return match?file+' opens the player client. In Steam Library → Tools, install '+match[0]+', then choose '+match[1]+' in its server folder.':''
}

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
    // Archived data is never evidence of a running installation.
    if(parts.slice(0,-1).some(p=>/^(?:backups?|archives?|archived|old|\.bak)(?:[ _.-].*)?$/i.test(p)))continue
    const old=names.get(name)
    const active=/^Pal\/Saved\/Config\/WindowsServer\/PalWorldSettings\.ini$/i.test(path)
    if(old?.active)continue
    if(!active&&old?.depth===parts.length&&old.path!==path){old.ambiguous=true;continue}
    // Prefer the active root file to copies in archives or backups.
    if(active||!old||parts.length<old.depth)names.set(name,{path,depth:parts.length,active})
  }
  const pick=(...choices)=>{
    let best
    for(const name of choices){
      const candidate=names.get(name)
      if(candidate&&(!best||candidate.depth<best.depth))best=candidate
    }
    return best?.path||''
  }
  const find=pattern=>{
    let best
    for(const [name,file] of names){
      if(pattern.test(name)&&(!best||file.depth<best.depth))best=file
    }
    return best?.path||''
  }
  const jarPattern=(/^(?:minecraft[_-]server|paper|spigot|purpur|fabric-server-launch|forge-server)(?:[._-][\w.+-]+)?\.jar$/)
  const mcJar=find(jarPattern)
  const matches=[
    ['mc',mcJar||pick('server.jar','bedrock_server.exe','server.properties')],
    ['pz',pick('startserver64.bat','startserver32.bat','servertest.ini')||find(/_sandboxvars\.lua$/)],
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
  const result=(id,launcher,config)=>{
    for(const file of [launcher,config]){
      if(file&&names.get(file.split('/').pop().toLowerCase())?.ambiguous)
        return {id,folder,launcher:'',config:'',problem:'Several matching installations were found. Select the exact server folder.'}
    }
    return {id,folder,launcher,config}
  }
  if(matches.length>1)return {...result('custom','',''),problem:'Several games were found. Select the folder for one dedicated server.'}
  if(!matches.length)for(const [id,[,clients]] of Object.entries(otherServerFiles)){
    const client=pick(...clients)
    if(client)return {...result(id,'',''),problem:clientLaunchProblem(client)}
  }
  for(const [id,[,,clients]] of Object.entries(steamServerFiles)){
    const client=pick(...clients)
    if(!client||client.includes('/')||matches.length&&matches[0][0]!==id)continue
    const server={vh:['start_headless_server.bat','valheim_server.exe'],dz:['startdedicated.bat','7daystodieserver.exe'],
      pw:['palserver.exe','palserver-win64-shipping.exe'],sf:['factoryserver.exe','factoryserver-win64-shipping.exe'],pz:['startserver64.bat','startserver32.bat']}
    if(!pick(...server[id]))return {...result(id,'',''),problem:clientLaunchProblem(client)}
  }
  // Never splice Minecraft files from sibling installations into a single suggestion.
  if(matches[0]?.[0]==='mc'){
    const roots=new Set()
    for(const [name,file] of names){
      if(jarPattern.test(name)||['server.jar','server.properties','bedrock_server.exe'].includes(name))
        roots.add(file.path.slice(0,file.path.lastIndexOf('/')+1))
    }
    if(roots.size>1)return {...result('mc','',''),problem:'Minecraft files are split across folders. Select just one server installation.'}
  }
  switch(matches[0]?.[0]){
    case 'mc':return result('mc',pick('start.bat','run.bat','bedrock_server.exe','server.jar',mcJar.split('/').pop().toLowerCase()),pick('server.properties'))
    case 'pz':{
      const sandbox=find(/_sandboxvars\.lua$/)
      const ini=sandbox.split('/').pop().replace(/_sandboxvars\.lua$/i,'.ini').toLowerCase()
      return result('pz',pick('startserver64.bat','startserver32.bat'),pick('servertest.ini',ini))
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

// Static installation references only. No download, process or website starts on page load.
globalThis.eccOtherGuides={
  mc:{title:'Minecraft · Java Edition server',steps:[
    'Start with an empty server folder outside your game launcher. For an existing world, back it up and use its current folder without replacing files.',
    'Choose a version that matches your players. Install the Java version required by that release and check java -version. For vanilla, download the server JAR from Minecraft. For a modpack, extract its server pack and follow its loader instructions.',
    'For Java vanilla, name the file server.jar. Open Terminal in this folder and run java -jar server.jar nogui. For a pack, use the supplied server startup script instead. Allow the first run to create its files.',
    'Read the Minecraft EULA. Only if you agree, change eula=false to eula=true in eula.txt. Start again, wait for Done, then type stop and wait for exit.',
    'Review server.properties while stopped. Set server-port, max-players and level-name. Keep online authentication enabled. Back up the world before switching versions.',
    'In ECC select the dedicated folder and the same JAR or server script. Check Java, memory, game port and working directory. Start once from ECC, watch for Done, then join with a matching Java client and check the player count.'
  ],links:[['Minecraft server download','https://www.minecraft.net/en-us/download/server'],['Minecraft EULA','https://www.minecraft.net/en-us/eula'],['Server files','https://docs.papermc.io/paper/reference/vanilla-data-files/']]},
  hy:{title:'Hytale · dedicated server',steps:[
    'Choose a separate folder with space for the server, assets and backups. Check java -version for Java 25 and allow at least 4 GB of memory.',
    'Use Hytale Manager to obtain the official downloader, or use the downloader linked in the server manual. Approve the downloader request in your browser. Install the matching server files and Assets.zip together.',
    'Point ECC at the extracted server installation. Verify Server/HytaleServer.jar and the actual location of Assets.zip. Keep the startup script and relative paths together.',
    'Start once and follow the server authorization prompt if requested. If necessary send /auth login device and approve the new request. Downloader authorization and server authorization are separate. Never share the codes.',
    'After authentication, stop gracefully. Back up universe/ and edit the server config.json while stopped. Check --bind for the address and game port (default UDP 5520).',
    'Start from ECC and check the server log for readiness. Join from a matching client on your LAN. If the versions differ, stop and update in Hytale Manager before retrying.'
  ],links:[['Hytale server manual','https://support.hytale.com/hc/en-us/articles/45326769420827-Hytale-Server-Manual']]},
  spt:{title:'SPT / Tushanka · server and optional Fika',steps:[
    'Update a licensed Escape from Tarkov installation. Use the SPT Installer to create a separate SPT copy in a new folder. Keep the original game untouched.',
    'Run SPT.Server.exe from the SPT installation. Wait for readiness. Open SPT.Launcher separately to test a local profile, then exit the game and close the test server cleanly.',
    'If using Fika, install the matching Fika server and client components by running the Fika installer from the SPT installation root. Start the server again and verify that the Fika server mod loaded without version errors.',
    'Check the server address in the SPT launcher and test a local connection. Back up profiles before editing network settings or mods. Close the test processes.',
    'Point ECC at SPT.Server.exe in the SPT copy. Do not select EscapeFromTarkov.exe or SPT.Launcher.exe. Check the server log and verify the profile separately.',
    'Optional headless hosting requires a separate compatible client and headless profile. Run FikaHeadlessManager.exe from the headless installation. Playing and hosting headless on one PC has limited support. Configure Fika Headless only after the normal SPT server works.'
  ],links:[['SPT Installer','https://forge.sp-tarkov.com/installer'],['Fika installation','https://github.com/project-fika/gitbook-wiki/blob/main/installing-fika/installation.md'],['Headless setup','https://github.com/project-fika/gitbook-wiki/blob/main/advanced-features/headless-client/local-headless-client.md']]},
  terraria:{title:'Terraria · dedicated server',steps:[
    'Locate TerrariaServer.exe in the matching PC distribution or extract the official dedicated server package into a clean folder. Terraria.exe is the game client.',
    'Run TerrariaServer.exe in that folder. Select or create a world, choose the player limit, game port and optional password. Once ready, type exit to save and close.',
    'Copy the example serverconfig.txt. Set the world file path, port and maxplayers. Set a password if needed. Keep the world backed up.',
    'Select TerrariaServer.exe in ECC with -config serverconfig.txt and the correct working folder. Verify the world opens without interactive prompts, then join from a matching client.'
  ],links:[['Terraria server setup','https://terraria.wiki.gg/wiki/Guide:Setting_up_a_Terraria_server']]},
  rust:{title:'Rust · dedicated server',steps:[
    'Install SteamCMD and choose an empty server folder. In SteamCMD use force_install_dir followed by your quoted folder path, then login anonymous, app_update 258550 validate and quit as separate commands.',
    'Find RustDedicated.exe. Choose a permanent server.identity name for this world. Start in the server directory with -batchmode +server.identity myserver +server.port 28015.',
    'Wait for the world to finish generating. Save and shut down cleanly. Create or edit server/myserver/cfg/server.cfg for hostname and player limits. Use distinct UDP ports for the game and query. Keep any RCON password private.',
    'Set ECC to RustDedicated.exe, the same working folder, identity and port. Verify the expected world in the log, join locally and check the roster.'
  ],links:[['Facepunch server guide','https://wiki.facepunch.com/rust/Creating-a-server']]},
  ark:{title:'ARK · dedicated server',steps:[
    'Match the game edition. Choose an empty folder per edition. Install SteamCMD, set force_install_dir to the quoted folder path and run login anonymous.',
    'Run app_update 376030 validate for Survival Evolved or app_update 2430930 validate for Survival Ascended. Wait for success and type quit.',
    'In ShooterGame/Binaries/Win64 find ShooterGameServer.exe for Evolved or ArkAscendedServer.exe for Ascended. Use the server guide to set an edition-compatible map, session name, game port and query port.',
    'Start from that folder. Wait for map loading to complete, save and shut down. Back up ShooterGame/Saved before editing GameUserSettings.ini and Game.ini under Saved/Config/WindowsServer.',
    'In ECC reuse that server binary, working folder and map arguments. Verify game and query ports, then join from a matching client.'
  ],links:[['ARK server setup','https://ark.wiki.gg/wiki/Server_Setup'],['SteamCMD','https://developer.valvesoftware.com/wiki/SteamCMD']]}
}
;globalThis.eccScriptTrace?.('finish','detect.js');
