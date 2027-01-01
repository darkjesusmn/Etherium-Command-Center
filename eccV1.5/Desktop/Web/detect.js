'use strict'
;globalThis.eccScriptTrace?.('start','detect.js');

// Keep executable matching independent of the selected template. A Custom
// profile or a mismatched game selection can still point at a player client.
const steamServerFiles={
  vh:['Valheim Dedicated Server','start_headless_server.bat or valheim_server.exe',['valheim.exe']],
  dz:['7 Days to Die Dedicated Server','startdedicated.bat or 7DaysToDieServer.exe',['7daystodie.exe','7daystodie_eac.exe','7dlauncher.exe']],
  pw:['Palworld Dedicated Server','PalServer.exe',['palworld.exe','palworld-win64-shipping.exe']],
  sf:['Satisfactory Dedicated Server','FactoryServer.exe',['factorygame.exe','factorygame-win64-shipping.exe','factorygamesteam.exe']],
  pz:['Project Zomboid Dedicated Server','ProjectZomboidServer.bat, StartServer64.bat or StartServer64_nosteam.bat',['projectzomboid64.exe','projectzomboid32.exe','projectzomboid.exe','projectzomboid64.bat','projectzomboid64showconsole.bat','projectzomboidopengldebug64.bat']]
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

// A filename is a setup hint only. It cannot verify an installation or migrate a saved profile.
const nonLauncherJar=/(?:^|[._ -])(?:installer|sources?|javadoc)(?:[._ -].*)?\.jar$/i
const minecraftServerJar=/^(?:minecraft[_-]server|paper|spigot|purpur|fabric-server(?:-launch)?|(?:neo)?forge(?:-server)?)(?:[._-][\w.+-]+)?\.jar$/
const serverEditionFiles={
  'server.jar':'mc','bedrock_server.exe':'bed','shootergameserver.exe':'ase','arkascendedserver.exe':'asa',
  'terrariaserver.exe':'terraria','rustdedicated.exe':'rust','hytaleserver.jar':'hy',
  'valheim_server.exe':'vh','7daystodieserver.exe':'dz','palserver.exe':'pw','palserver-win64-shipping.exe':'pw',
  'factoryserver.exe':'sf','factoryserver-win64-shipping.exe':'sf'
}
function editionForName(name){
  if(nonLauncherJar.test(name))return ''
  return minecraftServerJar.test(name)?'mc':Object.hasOwn(serverEditionFiles,name)?serverEditionFiles[name]:''
}
function serverEditionHint(path){
  return editionForName(String(path||'').trim().replace(/^"|"$/g,'').split(/[\\/]/).pop().replace(/[ .]+$/,'').toLowerCase())
}

// A directory picker supplies names relative to the parent of the chosen folder.
// Inspect names only. Never open configs, execute a launcher or transmit files.
function detectServer(files){
  const names=new Map()
  const editions=new Map()
  const launcherRoots=new Set()
  const pzLaunchers=['startserver64.bat','startserver64_nosteam.bat','projectzomboidserver.bat','startserver32.bat']
  const scripts=new Set([...pzLaunchers,'start_headless_server.bat','startdedicated.bat','spt.server.exe','aki.server.exe','spt.server.core.dll'])
  const inactive=p=>/(?:^|[ _.-])(?:backups?|archives?|archived|bak|rollback)(?:[ _.-]|$)|^old(?:[ _.-]|$)|^\.ecc-(?:server-update-|.*staging)/i.test(p)
  const parent=path=>path.slice(0,path.lastIndexOf('/')+1).toLowerCase()
  // The packaged shipping binary and the root launcher can belong to the same server.
  const installation=path=>parent(path).replace(/(^|\/)(?:pal|factorygame)\/binaries\/win64\/$/,'$1')
  let folder='',skipped=false
  for(const file of files){
    const parts=(file.webkitRelativePath||file.name||'').replaceAll('\\','/').split('/')
    if(parts.some(s=>!s||s==='.'||s==='..'||s.includes(':')))continue
    if(parts.length>1){
      const root=parts.shift()
      if(folder&&folder!==root)return {id:'custom',folder:'',launcher:'',config:'',problem:'Select one dedicated server folder at a time.'}
      folder=root
    }
    const path=parts.join('/'), name=parts.at(-1).toLowerCase()
    // Archived data is never evidence of a running installation.
    if(inactive(folder)||parts.slice(0,-1).some(inactive)){skipped=true;continue}
    if(name.endsWith('.jar')&&(nonLauncherJar.test(name)||parts.slice(0,-1).some(p=>/^(?:mods|plugins|libraries|versions)$/i.test(p))))continue
    const edition=editionForName(name)
    if(edition||scripts.has(name))launcherRoots.add(installation(path))
    if(edition)editions.set(edition,editions.has(edition)&&editions.get(edition)!==path?null:path)
    const old=names.get(name)
    const active=/^Pal\/Saved\/Config\/WindowsServer\/PalWorldSettings\.ini$/i.test(path)
    if(old?.active)continue
    if(!active&&old?.path&&old.path!==path&&(old.depth===parts.length||name==='server.exe')){old.ambiguous=true;continue}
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
  const mcJar=find(minecraftServerJar)
  const matches=[
    ['mc',mcJar||pick('server.jar','bedrock_server.exe','server.properties')],
    ['pz',pick(...pzLaunchers,'servertest.ini')||find(/_sandboxvars\.lua$/)],
    ['vh',pick('start_headless_server.bat','valheim_server.exe')],
    ['hy',pick('hytaleserver.jar','hytale-downloader-windows-amd64.exe')],
    ['pw',pick('palserver.exe','palserver-win64-shipping.exe','palworldsettings.ini')],
    ['sf',pick('factoryserver.exe','factoryserver-win64-shipping.exe')],
    ['dz',pick('7daystodieserver.exe','startdedicated.bat','serverconfig.xml')],
    ['spt',pick('spt.server.exe','aki.server.exe','spt.server.core.dll')],
    ['terraria',pick('terrariaserver.exe')||pick('terrariaserver.bat')],
    ['rust',pick('rustdedicated.exe')||pick('start_rust.bat')],
    ['ark',pick('shootergameserver.exe','arkascendedserver.exe')||pick('start_ark.bat')]
  ].filter(([,match])=>match)
  const reject=(id,problem)=>({id,folder,launcher:'',config:'',problem})
  if(skipped&&!names.size)return reject('custom','Choose an active server folder outside backups, archives and staging folders.')
  if(editions.has('mc')&&editions.has('bed'))
    return reject('mc','Both Minecraft Java and Bedrock servers were found. Select only the Java server JAR folder or the Bedrock folder containing bedrock_server.exe.')
  if(editions.has('ase')&&editions.has('asa'))
    return reject('ark','Both ARK editions were found. Select Survival Evolved (ShooterGameServer.exe) or Survival Ascended (ArkAscendedServer.exe) in its own folder.')
  if(matches.length>1)return reject('custom','Several games were found. Select the folder for one dedicated server.')
  const [edition]=editions.keys()
  if(['mc','hy','bed','ase','asa','rust','terraria'].includes(edition)&&!editions.get(edition))
    return reject(matches[0][0],'Several server launchers were found. Select one installation or choose the intended launcher manually.')
  if(launcherRoots.size>1)return reject('custom','Several server launchers were found. Select one installation or choose the intended launcher manually.')
  if(edition==='ase'&&pick('arkascended.exe','arkascended_be.exe')||edition==='asa'&&pick('shootergame.exe','shootergame_be.exe'))
    return reject('ark','The ARK player client belongs to a different edition. Select the dedicated server folder for Survival Evolved or Survival Ascended.')
  if(edition==='mc'&&pick('minecraft.windows.exe'))
    return reject('mc','A Bedrock player client was found with a Java server. Select the separate Minecraft Java server folder.')
  for(const [manifest,target] of [['appmanifest_376030.acf','ase'],['appmanifest_2430930.acf','asa'],['appmanifest_258550.acf','rust']]){
    if(names.has(manifest)&&edition&&target!==edition)
      return reject('custom','The Steam server package and executable do not match. Select a separate folder for one server and verify its app ID.')
  }
  const result=(id,launcher,config)=>{
    if(skipped&&!launcher&&!config)return reject(id,'Choose an active server folder outside backups, archives and staging folders.')
    // A generic executable suggestion may itself be a nested player client.
    // A config alone also cannot establish that the server is installed.
    const candidate=launcher||(otherServerFiles[id]&&pick(...otherServerFiles[id][1]))
    const problem=candidate&&clientLaunchProblem(candidate)
    if(problem)return {id,folder,launcher:'',config:'',problem}
    if(launcher&&config){
      const base=installation(launcher),dir=parent(config)
      if(!dir.startsWith(base)&&!base.startsWith(dir))
        return reject(id,'The launcher and configuration belong to separate folders. Choose a single server installation.')
    }
    for(const file of [launcher,config]){
      if(file&&names.get(file.split('/').pop().toLowerCase())?.ambiguous)
        return {id,folder,launcher:'',config:'',problem:'Several matching installations were found. Select the exact server folder.'}
    }
    return {id,folder,launcher,config,...(edition&&launcher?{edition}:{})}
  }
  for(const [id,[,clients]] of Object.entries(otherServerFiles)){
    const client=pick(...clients)
    if(!client)continue
    if(!matches.length)return reject(id,clientLaunchProblem(client))
    if(matches[0][0]!==id||!edition&&['mc','ark','rust','terraria'].includes(id))
      return reject(matches[0][0],clientLaunchProblem(client)+' Select one dedicated server folder.')
  }
  for(const [id,[,,clients]] of Object.entries(steamServerFiles)){
    const client=pick(...clients)
    if(!client)continue
    if(matches.length&&matches[0][0]!==id)
      return reject(matches[0][0],clientLaunchProblem(client)+' Select one dedicated server folder.')
    const server={vh:['start_headless_server.bat','valheim_server.exe'],dz:['startdedicated.bat','7daystodieserver.exe'],
      pw:['palserver.exe','palserver-win64-shipping.exe'],sf:['factoryserver.exe','factoryserver-win64-shipping.exe'],pz:pzLaunchers}
    if(!pick(...server[id]))return {...result(id,'',''),problem:clientLaunchProblem(client)}
  }
  // Never splice Minecraft files from sibling installations into a single suggestion.
  if(matches[0]?.[0]==='mc'){
    const roots=new Set()
    for(const [name,file] of names){
      if(minecraftServerJar.test(name)||['server.jar','server.properties','bedrock_server.exe'].includes(name))
        roots.add(file.path.slice(0,file.path.lastIndexOf('/')+1))
    }
    if(roots.size>1)return {...result('mc','',''),problem:'Minecraft files are split across folders. Select just one server installation.'}
    const config=pick('server.properties')
    if(edition==='bed')return result('mc',pick('bedrock_server.exe'),config)
    const script=pick('start.bat','run.bat')
    return result('mc',script&&roots.has(script.slice(0,script.lastIndexOf('/')+1))?script:pick('server.jar')||mcJar,config)
  }
  switch(matches[0]?.[0]){
    case 'pz':{
      const sandbox=find(/_sandboxvars\.lua$/)
      const ini=sandbox.split('/').pop().replace(/_sandboxvars\.lua$/i,'.ini').toLowerCase()
      return result('pz',pick(...pzLaunchers),pick('servertest.ini',ini))
    }
    case 'vh':return result('vh',pick('start_headless_server.bat','valheim_server.exe'),pick('adminlist.txt'))
    case 'hy':return result('hy',pick('hytaleserver.jar')||pick('start.bat'),pick('config.json'))
    case 'pw':return result('pw',pick('palserver.exe','palserver-win64-shipping.exe'),pick('palworldsettings.ini'))
    case 'sf':return result('sf',pick('factoryserver.exe','factoryserver-win64-shipping.exe'),pick('game.ini'))
    case 'dz':{
      const launcher=pick('7daystodieserver.exe','startdedicated.bat'),config=pick('serverconfig.xml')
      if(launcher&&config&&launcher.slice(0,launcher.lastIndexOf('/')+1)!==config.slice(0,config.lastIndexOf('/')+1))
        return reject('dz','Select the 7 Days to Die server folder containing the launcher and its configuration.')
      return result('dz',launcher,config)
    }
    case 'spt':return result('spt',pick('spt.server.exe','aki.server.exe'),pick('http.json'))
    case 'terraria':case 'rust':case 'ark':return result(matches[0][0],matches[0][1],'')
    default:return result('custom',pick('start.bat','run.bat','server.exe')||find(/\.(?:exe|bat|jar)$/),pick('config.json','server.ini')||find(/\.(?:ini|cfg|toml|json|ya?ml|xml|properties)$/))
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
    'Stop Hytale. Run the official downloader yourself on the server PC. Approve its browser request and extract the matching server files and Assets.zip together.',
    'Point ECC at the extracted installation. Verify Assets.zip in the installation root and HytaleServer.jar either there or inside Server. Keep only one server JAR in those two locations.',
    'Start once and follow the server authorization prompt if requested. If necessary send /auth login device and approve the new request. Downloader authorization and server authorization are separate. Never share the codes.',
    'After authentication, stop gracefully. Keep the existing universe/ intact and edit the server config.json while stopped. Check --bind for the address and game port (default UDP 5520).',
    'Start from ECC and check the server log for readiness. Join from a matching client on your LAN. If the versions differ, stop, update with the official downloader and verify files in Hytale Manager before retrying.'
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
    'Run TerrariaServer.exe directly. The 1.4.6.2 BAT restarts after exit. Select or create a world, choose the player limit, game port and optional password. Once ready, type exit to save and close.',
    'Keep the ZIP as a reference. In serverconfig.txt uncomment world=, port= and maxplayers=. Set the full .wld path, port and player limit. Protect your world before editing.',
    'Select TerrariaServer.exe in ECC with -config serverconfig.txt and the correct working folder. Verify the world opens without interactive prompts, then join from a matching client.'
  ],links:[['Terraria server setup','https://terraria.wiki.gg/wiki/Guide:Setting_up_a_Terraria_server']]},
  rust:{title:'Rust · dedicated server',steps:[
    'Install SteamCMD and choose an empty server folder. In SteamCMD use force_install_dir followed by your quoted folder path, then login anonymous, app_update 258550 validate and quit as separate commands.',
    'Find RustDedicated.exe. Choose a permanent server.identity name for this world. Start in the server directory with -batchmode +server.identity myserver +server.port 28015.',
    'Wait for the world to finish generating. Save and shut down cleanly. Create or edit server/myserver/cfg/server.cfg for hostname and player limits. Use distinct UDP ports for the game and query. Keep any RCON password private.',
    'Set ECC to RustDedicated.exe, the same working folder, identity and port. Verify the expected world in the log, join locally and check the roster.'
  ],links:[['Facepunch server guide','https://wiki.facepunch.com/rust/Creating-a-server']]},
  ark:{title:'ARK · dedicated server',steps:[
    'For new installs, choose an empty folder per edition. Use SteamCMD with force_install_dir and the quoted path. Use login anonymous only if permitted. Stop on an access error. Skip installation for existing servers.',
    'For a fresh install run app_update 376030 validate for Survival Evolved or app_update 2430930 validate for Survival Ascended. Wait for success and type quit.',
    'In ShooterGame/Binaries/Win64 use ShooterGameServer.exe with TheIsland?listen?Port=7777?QueryPort=27015 for Evolved or ArkAscendedServer.exe with TheIsland_WP?listen -port=7777 for Ascended. Check your map and ports first.',
    'Protect existing saves first. Start from that folder. After map loading, save and stop cleanly. Check GameUserSettings.ini and Game.ini under ShooterGame/Saved/Config/WindowsServer. They may be absent before first launch.',
    'In ECC reuse the tested binary, working folder and arguments. Verify the game port and, for Evolved, its adjacent peer and query ports. Join from a matching client.'
  ],links:[['ARK server setup','https://ark.wiki.gg/wiki/Server_Setup'],['SteamCMD','https://developer.valvesoftware.com/wiki/SteamCMD']]}
}
;globalThis.eccScriptTrace?.('finish','detect.js');

// Instructions only. The user checks each result in the named application.
// A profile, a running process and a successful connection are separate checks.
globalThis.eccInstallGuides=(()=>{
  const step=(title,where,text,check)=>({title,where,text,check})
  const steam=product=>step('Find the dedicated server','Steam on the server PC',
    'Sign in. Under Library, open the filter, enable Tools and search for '+product+'. Match the build your players use.',
    'The selected tool is '+product+'.')
  const install=step('Install from Steam','Steam · Downloads',
    'Back up existing saves and settings. For a new server, select Install, review the terms and choose a writable library with enough space. Resume interrupted transfers in Downloads. Existing hosts can skip installation.',
    'Steam shows the server installed with no download pending.')
  const locate=(server,client)=>step('Locate the server folder','Steam · File Explorer → ECC',
    'Right-click the dedicated tool → Manage → Browse local files. Choose that folder in ECC and check the launcher, write access and free space. '+client+' opens the player client.',
    'File Explorer shows '+server+' in the server installation.')
  const create=(text,check)=>step('Review and create','ECC · Verify & create',
    text+' Review the values and create the profile once. If already saved, open it in Profiles.',
    check||'Profiles shows one saved entry. Offline verification has no unresolved launch blockers.')
  const cmd=step('Prepare SteamCMD','SteamCMD on Windows',
    'Use Valve’s SteamCMD in its own folder. Back up existing saves and settings. For a new server, enter force_install_dir followed by the quoted path to a separate writable folder with enough space.',
    'SteamCMD accepts the destination before login. Existing hosts can skip the download.')
  const depot=id=>step('Install the server package','SteamCMD',
    'Check the publisher’s current access rules. If anonymous access is allowed for a new install, enter login anonymous, then app_update '+id+' validate. Wait for success before quit. If denied, check the required entitlement.',
    'SteamCMD reports success for app '+id+'. Existing hosts have checked their installed edition.')
  return {
    pw:{title:'Palworld Dedicated Server',source:'https://docs.palworldgame.com/getting-started/deploy-dedicated-server/',provider:'Steam · Pocketpair',launcher:'PalServer.exe',steps:[
      steam('Palworld Dedicated Server'),install,locate('PalServer.exe','Palworld.exe'),
      step('Generate server settings','File Explorer · PalServer.exe',
        'For a fresh install, run PalServer.exe once from its own folder. Wait for initialization. In the fresh server console press Ctrl+C and wait for exit before editing. Skip first run if settings already exist.',
        'The server has exited and Pal/Saved/Config/WindowsServer exists.'),
      step('Prepare the configuration','File Explorer · Text editor',
        'Open Pal/Saved/Config/WindowsServer/PalWorldSettings.ini. Only if missing or empty, seed it from DefaultPalWorldSettings.ini. Back up a populated file and keep its values.',
        'The active INI contains world settings. The default file is unchanged.'),
      step('Configure your server','Text editor · ECC profile wizard',
        'Set ServerName and ServerPlayerMaxNum. Keep ServerPassword separate from AdminPassword and enter them privately. Select PalServer.exe and the actual game port. -port=8211 sets the UDP listener. PublicPort and -publicport advertise a port.',
        'The profile matches the launch port and the active settings file.'),
      create('Check slots and review -publiclobby. For REST, enable RESTAPIEnabled, match RESTAPIPort and HTTP or HTTPS, and set AdminPassword privately.'),
      step('Test a direct connection','ECC · Server Control → Palworld',
        'Start once and wait for initialization. From a matching client, open Join Multiplayer Game and enter the server LAN address and game port, normally 8211. Use the player credential if requested.',
        'You enter the intended world. The roster and slot limit match. Test outside access separately.')
    ]},
    vh:{title:'Valheim Dedicated Server',source:'https://www.valheimgame.com/support/a-guide-to-dedicated-servers/',provider:'Steam · Iron Gate',launcher:'start_headless_server.bat',steps:[
      steam('Valheim Dedicated Server'),install,locate('start_headless_server.bat and valheim_server.exe','Valheim.exe'),
      step('Protect the original launcher','File Explorer',
        'Preserve start_headless_server.bat. Identify the existing launcher for this world. ECC keeps its generated files inside ECC.',
        'You can identify the intended launcher by name.'),
      step('Set up the world','ECC profile wizard · Launcher',
        'Check -name, -world, -password and -port privately. Reuse your world name and replace example passwords. Choose a base port from 1 to 65534 for UDP port and port+1, normally 2456–2457. Check the shipped BAT for -crossplay before choosing LAN.',
        'The settings for valheim_server.exe match the intended world and network mode.'),
      step('Configure your server','ECC profile wizard · Launcher',
        'Select the dedicated folder and the first game port. Select a supported BAT for inherited settings or valheim_server.exe with explicit settings. Review the effective settings before launch.',
        'The launcher path, world and first game port agree.'),
      create('Keep the same working BAT or executable. For Managed copy, apply it in Server Manager → Launcher after saving and verify again.',
        'The saved profile points to the intended launcher.'),
      step('Test the selected network mode','ECC · Server Control → Valheim',
        'Start that same copy once. Wait for Game server connected. For Steam LAN use the LAN address and game port. For crossplay use only a join code, server list or public endpoint. Use Ctrl+C in the console to stop cleanly.',
        'Confirm the expected world in the client. ECC may show a connection count without player names.')
    ]},
    mc:{title:'Minecraft Java Edition',source:'https://www.minecraft.net/en-us/download/server',provider:'Minecraft · Mojang',launcher:'server.jar',steps:[
      step('Choose Java Edition','Minecraft website · Terminal',
        'Choose the Java Edition server for your release. Review the Minecraft EULA and privacy policy before downloading. Check java -version against that release. For a server pack, follow its own loader and startup script.',
        'You agree to the terms and the installed Java version matches the server.'),
      step('Get the server JAR','Minecraft website · File Explorer',
        'Choose the server JAR and save it in an empty writable folder with room for the world. Show file extensions and record its actual name. For an existing world, back it up and use its current folder.',
        'Guided checks require server.jar. For other names, loaders or packs use Manual setup with the actual launcher.'),
      step('Generate the license file','Terminal · Server folder',
        'For a fresh server, open Terminal in that folder. Run java -jar server.jar nogui using the actual filename. The first run normally stops for license review.',
        'eula.txt is beside the server JAR. If missing, check the folder and Java error.'),
      step('Review the Minecraft EULA','Text editor · eula.txt',
        'Read the linked license. Only if you agree, change eula=false to eula=true yourself and save. If you decline, stop setup.',
        'Your own license choice is saved before another launch.'),
      step('Create the first world','Text editor · Server console',
        'Set level-name in server.properties before world creation or reuse the generated world. Run the same JAR again. Wait for Done, issue save-all, then stop.',
        'The server exits cleanly and the selected world folder contains level.dat.'),
      step('Configure your server','ECC profile wizard · Launcher',
        'Choose the folder containing server.jar. Use Manual setup for a pack launcher. Match the configured server-port, normally TCP 25565. Allow enough memory for Windows alongside Java.',
        'The selected JAR, world name and port match the files on disk.'),
      create('Check the Java launch source and server.properties.'),
      step('Join and reconnect','ECC · Server Control → Minecraft Java Edition',
        'Start once and wait for Done. In Multiplayer → Direct Connection enter the server address and configured TCP port. Leave, save, restart cleanly and reconnect.',
        'The same world loads and the console records the player joining.')
    ]},
    bed:{title:'Minecraft Bedrock Dedicated Server',source:'https://www.minecraft.net/en-us/download/server/bedrock',provider:'Minecraft · Microsoft',launcher:'bedrock_server.exe',steps:[
      step('Choose Bedrock Edition','Minecraft website',
        'Select Bedrock Dedicated Server for Windows. Match a stable release to the players’ Bedrock build. Review the license and privacy terms before continuing.',
        'The Windows server package matches the intended client release.'),
      step('Get the Windows archive','Minecraft website · Browser',
        'If you accept the terms, select the Windows download and wait for the complete ZIP. Existing hosts should back up the worlds, packs and settings and skip replacement.',
        'The ZIP is complete or the existing installation is backed up.'),
      step('Extract the entire ZIP','File Explorer',
        'Use Extract All into its own empty writable folder with space for worlds and backups. Keep the archive layout intact. Open an existing installation in place.',
        'The extracted folder opens outside the ZIP.'),
      step('Check the dedicated files','File Explorer · Text editor',
        'Locate bedrock_server.exe and server.properties. Check allowlist.json, permissions.json and pack folders. Use the Windows dedicated executable directly.',
        'The executable and its supporting files are together.'),
      step('Prepare the first world','Text editor · Bedrock console',
        'Set level-name to the intended world folder. Review allow-list, permissions, resource packs and behavior packs. Run bedrock_server.exe, check world loading and use stop for a clean exit.',
        'The chosen world exists under worlds and the console has closed cleanly.'),
      step('Configure your server','ECC profile wizard · Server details',
        'Check server-port and server-portv6 in server.properties, normally UDP 19132 and 19133. Match the IPv4 game port and the full folder containing bedrock_server.exe.',
        'The selected Bedrock executable and port agree with the server console.'),
      create('Provisional test. Check the native server executable, both UDP ports and the selected world.'),
      step('Join from another device','Bedrock client · Servers → Add Server',
        'Start once and check the listening ports. Use a second matching Bedrock device on the LAN with the host IPv4 address and game port. Same-PC testing needs Microsoft’s separate Windows loopback setup.',
        'The console roster shows your player. Stop cleanly, restart and confirm the saved world reloads.')
    ]},
    hy:{title:'Hytale dedicated server',source:'https://support.hytale.com/hc/en-us/articles/45326769420827-Hytale-Server-Manual',provider:'Hypixel Studios · Hytale Downloader',launcher:'Server/HytaleServer.jar',steps:[
      step('Check Java and memory','Terminal · Task Manager',
        'Run java -version and check system memory. Hytale needs Java 25 and at least 4 GB of system memory. Size the heap from available headroom after Windows and other services.',
        'Java reports version 25 and memory is available for the server.'),
      step('Get the Hytale Downloader','Hytale Server Manual · File Explorer',
        'Use the official Hytale Downloader CLI archive for Windows. Extract it and read QUICKSTART.md. Choose a writable server folder with enough space. Back up existing files before any change.',
        'The downloader and its instructions are available. Existing hosts can check their files directly.'),
      step('Authorize downloads','Terminal · Browser',
        'Start the Windows downloader for the release matching your client. Complete its OAuth sign-in privately. Retry an expired prompt with a fresh code.',
        'The downloader finishes the selected release without an authorization error.'),
      step('Install the server files','File Explorer',
        'Extract the release into its own clean root or verify the existing folder. Keep Assets.zip in the installation root. Use exactly one server JAR, either HytaleServer.jar at the root or Server/HytaleServer.jar.',
        'Both the JAR and assets belong to the same release.'),
      step('Authenticate the server','Hytale server console · Browser',
        'Use the supplied start script. In the server console run /auth login device and complete this separate sign-in privately. Renew expired prompts. Wait for authentication and world readiness, then stop cleanly.',
        'The console confirms authentication and a loaded world. The first process has exited.'),
      step('Configure your server','ECC profile wizard · Launcher',
        'Select the supplied launcher or resolve the JAR and assets from the actual working directory. From Server, use HytaleServer.jar with --assets ../Assets.zip. Match the QUIC listener, normally UDP 5520.',
        'The launcher resolves both files and the game port matches the configured bind.'),
      create('Review memory, working directory and launch arguments. Keep authentication codes private.'),
      step('Check authentication after restart','ECC · Server Control → Hytale',
        'Start once and check authentication again. If needed, complete the server login again. Once the world is ready, join from the matching client using the server address and UDP port.',
        'The intended world loads and the host shows the connected player.')
    ]},
    spt:{title:'SPT solo',source:'https://sp-mod.com/installer',provider:'SPT Installer',launcher:'SPT.Server.exe',steps:[
      step('Check Escape from Tarkov','Battlestate Games Launcher',
        'Sign in privately on the host PC. Confirm your licensed Escape from Tarkov installation is up to date. Close the game and official launcher before copying.',
        'The licensed game is installed locally and its update has finished.'),
      step('Choose an empty folder','File Explorer',
        'Allow space for a full copy and installer cache. Choose a separate writable folder outside the live game, Desktop, Downloads and Program Files. For existing SPT, back up profiles and skip installation.',
        'The new destination is empty and separate, or your current SPT copy is backed up.'),
      step('Run the official installer','SPT website · SPT Installer',
        'Choose Download Installer. Run it, select the destination and a compatible SPT release. Resolve prerequisite warnings before Start Install. Wait for the copy and patching to finish.',
        'The installer reports completion without unresolved warnings. Close it.'),
      step('Verify the copy','File Explorer · SPT server console',
        'Find SPT.Launcher.exe in the SPT root. Look for SPT.Server.exe there or in SPT_Runtime. Start only that backend and wait for Happy Playing.',
        'The backend is ready and there is only one running copy.'),
      step('Test without mods','SPT.Launcher.exe · Game',
        'Choose the local server, create a clean player profile and complete a solo raid. Close the game, then the launcher and backend before changing files.',
        'The player profile retains its progress and all three processes have closed.'),
      step('Configure your server','ECC profile wizard · Launcher',
        'Select the SPT installation and SPT.Server.exe. Keep solo access on this PC. Check the actual local backend address and port in the server output.',
        'ECC targets the backend in your separate SPT copy.'),
      create('Keep the local address and verify the backend filename.', 'The saved SPT profile has passed its offline file check.'),
      step('Test a local session','ECC · Server Control → SPT.Launcher.exe',
        'Start the backend once. Wait for Happy Playing before opening the player launcher on this PC. Load the same player profile and verify a clean solo session.',
        'The local game opens with the expected character and progress.')
    ]},
    fika:{title:'Fika co-op',source:'https://wiki.project-fika.com/installing-fika/installation',provider:'Project Fika · Fika Installer',launcher:'SPT.Server.exe',steps:[
      step('Confirm a clean SPT game','SPT solo · File Explorer',
        'Finish the SPT solo guide first. Verify a solo raid, then close the game, launcher and backend. Back up the SPT profiles and configuration before adding Fika.',
        'The clean SPT game worked and a backup is available.'),
      step('Match the releases','Project Fika installation guide',
        'Check compatible SPT and Fika versions for the host and every player. Use the official installer for those releases. If Fika already works, verify it before considering changes.',
        'All participants have compatible releases and their own licensed installations.'),
      step('Install Fika','File Explorer · Fika Installer',
        'Find the SPT root beside SPT.Launcher.exe. If SPT.Server.exe is in SPT_Runtime, confirm installer support for that layout first. Follow the matching Fika-Installer.exe instructions and choose Install Fika.',
        'The installer confirms success in the intended SPT folder.'),
      step('Verify both components','SPT.Server.exe · SPT.Launcher.exe',
        'Start the backend. Confirm its Fika module loaded, then launch the local game. Check the Fika and SPT versions on the main menu and look for Online players.',
        'The backend reports Fika loaded and the client shows the player widget.'),
      step('Check LAN access','Command Prompt · Server console',
        'Run ipconfig on the host and find the active Ethernet or Wi-Fi IPv4 address. Compare it with the backend listener before changing any bind. Keep a working listener. Check TCP 6969 for the backend and UDP 25565 for raids.',
        'You have the active LAN address and the actual backend and raid ports.'),
      step('Configure the backend','ECC · Existing SPT profile',
        'Reuse the working SPT profile. Match SPT.Server.exe and the actual backend port. Only investigate a bind change after checking the active LAN address and current listener against Fika’s hosting guide.',
        'The backend profile, host address and installed Fika version agree.'),
      step('Review the host and peer','ECC · Profiles → Peer SPT.Launcher',
        'Verify the existing profile or create it once if missing. Keep one running backend. On the peer open Settings → Add New Server and enter the verified host LAN address and backend port.',
        'The peer reaches the host and can select or create a player profile.'),
      step('Test a co-op raid','SPT.Launcher · Fika game clients',
        'Sign in using the same LAN host, check Online players and join one co-op raid together. If login works but the raid fails, recheck the separate UDP raid path.',
        'Both players enter the same raid and can return to the menu.')
    ]},
    head:{title:'Fika remote headless',source:'https://wiki.project-fika.com/advanced-features/headless-client/remote-headless-client',provider:'Project Fika · Headless Manager',launcher:'FikaHeadlessManager.exe',steps:[
      step('Choose the headless PC','Project Fika · Remote headless guide',
        'Complete a Fika co-op raid first. Check the remote headless requirements and choose a Windows PC with room for the full game. Identify the backend PC and gaming PC separately.',
        'You know which PC runs the backend, headless client and player game.'),
      step('Prepare the full game','Battlestate Games Launcher · File Explorer',
        'Install the licensed Escape from Tarkov game on the headless PC. Prepare its own matching, working SPT and Fika installation in a separate folder. Stop running copies and back up the profiles.',
        'The headless PC has the full game and a working SPT/Fika root.'),
      step('Install headless components','Fika Installer · Advanced options',
        'On the headless PC use Fika-Installer.exe for the installed SPT layout. Open Advanced options, select Install Fika Headless, then Create a new headless profile. Close the installer when complete.',
        'The headless profile is created and the installed manager is present.'),
      step('Start the backend first','SPT server console',
        'Start SPT.Server.exe once on the backend PC. Wait for Happy Playing. Check the actual LAN address and listening port from the headless PC before troubleshooting any bind setting.',
        'One backend is ready and the headless PC can reach its endpoint.'),
      step('Start the headless client','Fika Headless Manager',
        'Check the installed manager filename against FikaHeadlessManager.exe. Run it once and leave the manager and client consoles open. Wait for the client to load. Keep the player launcher on the gaming PC.',
        'The headless client connects to the ready backend. No second manager is running.'),
      step('Track each process separately','ECC · Profiles',
        'ECC manages local processes only. Check the backend on its own PC. Keep the headless manager separate on the dedicated PC and use its own console for status.',
        'Each running process belongs to the intended PC and role.'),
      step('Review the existing setup','ECC · Profiles → Fika consoles',
        'Verify the existing SPT profile on the backend PC and the independent manager on the headless PC. Reuse the running processes. After a restart bring the backend up first, then run the manager once.',
        'One ready backend and one connected headless client remain visible.'),
      step('Test the remote host','Gaming PC · SPT.Launcher → Fika',
        'Open the player launcher only on the gaming PC. Choose Use Headless Host and Start. Wait for the raid, finish it and confirm the headless session clears.',
        'The raid runs on the headless PC and the client returns to an idle state.')
    ]},
    pz:{title:'Project Zomboid Dedicated Server',source:'https://pzwiki.net/wiki/Dedicated_server',provider:'Steam · The Indie Stone',launcher:'StartServer64.bat (Steam) or StartServer64_nosteam.bat (non-Steam)',steps:[
      steam('Project Zomboid Dedicated Server'),install,locate('StartServer64.bat, its nosteam variant or a supplied ProjectZomboidServer.bat','ProjectZomboid64.exe'),
      step('Create the administrator','File Explorer · Server console',
        'Build 27379959 uses bundled Java and sets both heap limits to 16 GB. Check free RAM first. For Steam run StartServer64.bat once. Set the admin password privately if asked. After startup type quit, wait for saving, then dismiss the pause.',
        'The console has closed and the selected server name is known.'),
      step('Find the world settings','File Explorer · Server account',
        'Under the server account, open Zomboid/Server or the configured data folder. Match the .ini and _SandboxVars.lua by name, often servertest. On build 27379959 the Steam BAT forwards two arguments and the nosteam BAT forwards none.',
        'Both files match the same server and world.'),
      step('Configure your server','ECC profile wizard · Launcher',
        'Match the BAT, server name, INI and player limit. Earlier builds used UDP 16261 for game and query, 16262 for direct connections. Check this build before sharing the game port.',
        'The launch name matches the settings pair and you know the actual game port.'),
      create('Check heap limits. Apply any Managed copy in Server Manager and verify before launch.'),
      step('Join the selected world','ECC · Server Control → Project Zomboid',
        'After startup check Join and Favorites on this build. Add the LAN address and game port, join and reconnect. Test vanilla first. If supported, put Workshop item IDs in WorkshopItems and mod IDs in Mods.',
        'The player enters the selected world and appears on its roster.')
    ]},
    sf:{title:'Satisfactory Dedicated Server',source:'https://satisfactory.wiki.gg/wiki/Dedicated_servers',provider:'Steam · Coffee Stain',launcher:'FactoryServer.exe',steps:[
      steam('Satisfactory Dedicated Server'),install,locate('FactoryServer.exe','FactoryGame.exe'),
      step('Start the server process','Server PC · FactoryServer.exe',
        'Reuse a running instance or run FactoryServer.exe once. Check TCP and UDP 7777. Version 1.1 tried up to 512 TCP ports starting at 8888 for reliable messaging. On 1.2.6 record the actual game and reliable ports.',
        'The server is listening and you have recorded both bound ports.'),
      step('Claim your factory','Satisfactory PC client · Server Manager',
        'Use Add Server with the host and game port. Verify the host before trusting it. Claim only an unclaimed server and set the admin password privately. For existing claims, authenticate or contact the owner. Create or load the factory.',
        'The manager shows the correct server, ownership and running world.'),
      step('Configure your server','ECC profile wizard · Launcher',
        'Match FactoryServer.exe and the game port. In 1.1 an unavailable fixed -ReliablePort= prevents startup. Verify the chosen TCP port on this build. Save and stop the test instance before ECC starts it. Never start a second copy.',
        'The profile matches the game listener and the first process has stopped.'),
      create('ECC defaults to -ReliablePort=8888. Check availability. Set the HTTPS API token privately for graceful shutdown.'),
      step('Reconnect to the factory','ECC · Server Control → Satisfactory PC client',
        'Start once and confirm the bound ports again. In Server Manager reconnect, check the claim persisted, then join the game. If access changed, verify the host before attempting recovery.',
        'The expected factory loads and the player appears on the server.')
    ]},
    dz:{title:'7 Days to Die Dedicated Server',source:'https://support.7daystodie.com/hc/en-us/articles/50318172509972-V3-0-Dead-Hot-Summer-Release-Note',provider:'Steam · The Fun Pimps',launcher:'7DaysToDieServer.exe',steps:[
      steam('7 Days to Die Dedicated Server'),install,locate('startdedicated.bat, 7DaysToDieServer.exe and serverconfig.xml','7DaysToDie.exe'),
      step('Check the active configuration','File Explorer · Text editor',
        'Build 27247313 uses -configfile=serverconfig.xml in startdedicated.bat. Keep the BAT intact. When migrating V2.6 to V3.0, use Sandbox Options in game to generate SandboxCode for moved settings in the updated XML.',
        'The dedicated executable and version-matched configuration belong to this server.'),
      step('Initialize the world','Text editor · Server console',
        'Check GameWorld and GameName (stock Navezgane and MyGame). This BAT deletes older logs. If safe, run startdedicated.bat once from the server folder. After loading, use saveworld then shutdown in an authorized console. Wait for exit.',
        'The intended world has a save and the first process has stopped.'),
      step('Configure your server','ECC profile wizard · Launcher',
        'Use 7DaysToDieServer.exe and serverconfig.xml for guided setup. Use Manual setup for other XML names. Stock capacity is 8. Check TCP 26900 and UDP 26900–26903 for the default port. Support lists UDP 26903 as unused but recommends allowing it.',
        'The launcher, XML path and configured base port agree.'),
      create('Check -configfile, ServerPort and capacity. Use Original for the EXE. Verify before launch.'),
      step('Join the saved world','ECC · Server Control → 7 Days to Die',
        'Start once. Wait for the world and listener to be ready. Check Connect to IP on the matching game build and enter the host address and base game port. Verify the map and settings before introducing mods.',
        'The expected world loads and the server records the player joining.')
    ]},
    terraria:{title:'Terraria vanilla PC server',source:'https://terraria.org/',provider:'Re-Logic · Terraria',launcher:'TerrariaServer.exe',steps:[
      step('Select the PC version','Terraria website',
        'Download PC Dedicated Server from the Terraria website footer. Match the vanilla PC client release. This guide covers 1.4.6.2. Keep tModLoader and TShock separate.',
        'The server package and intended PC clients have matching versions.'),
      step('Prepare the server folder','File Explorer',
        'Extract the entire Windows folder to a clean writable location. Keep the original ZIP for its serverconfig.txt sample. For existing servers, back up your .wld and settings separately and skip replacement.',
        'TerrariaServer.exe is present. Terraria.exe opens the player game.'),
      step('Create or choose a world','TerrariaServer.exe · Console',
        'Run TerrariaServer.exe directly. The 1.4.6.2 start-server.bat restarts it after exit. Select or create a world. Enter the player limit, TCP port and optional password privately when prompted.',
        'The console shows the selected world running on the configured port, normally 7777.'),
      step('Save the first session','Server console · File Explorer',
        'Enter exit to save and stop. Wait for the process to finish. Locate the selected .wld under the account running the server and copy its complete path.',
        'The world file has a current save time and the server has exited.'),
      step('Set up automatic loading','Text editor · Server configuration',
        'In the extracted serverconfig.txt, remove # from world=, maxplayers= and port=. Set world to the full .wld path. Choose capacity and port, for example 8 and 7777. Run TerrariaServer.exe -config "serverconfig.txt" from that folder. Test exit.',
        'The same world loads without a selection prompt and saves on exit.'),
      step('Configure your server','ECC profile wizard · Launcher',
        'Choose TerrariaServer.exe, the full server folder, the same -config argument and the configured TCP port. Use your tested configuration and preserve your world.',
        'The executable, existing configuration and world path match the unattended test.'),
      create('Provisional test. Confirm the vanilla server build, player limit and working world configuration.'),
      step('Test a PC connection','ECC · Live Logs → Terraria Multiplayer',
        'Confirm the world in the console. On matching 1.4.6 PC clients, open Multiplayer and choose the local broadcast session or + Add Server. Enter the LAN address and configured port if requested. Check other platforms separately.',
        'The matching PC joins the saved world and the console reports the player.')
    ]},
    rust:{title:'Rust Dedicated Server',source:'https://wiki.facepunch.com/rust/Creating-a-server',provider:'Facepunch · SteamCMD',launcher:'RustDedicated.exe',steps:[
      cmd,depot('258550'),
      step('Check the installation','File Explorer · Server folder',
        'Open the stable server installation. Locate RustDedicated.exe and its supporting files. RustClient.exe starts the player game. Back up the server folder before changing an existing instance.',
        'The server executable is present in its own installation root.'),
      step('Choose a permanent identity','Text editor · Launch arguments',
        'Before first boot choose a unique identity, for example +server.identity home1. Reuse it on every launch. Set +server.hostname for players. The ECC profile name is a separate label.',
        'You have recorded one identity and the intended server name.'),
      step('Generate the map','Terminal · Rust server console',
        'Launch RustDedicated.exe with -batchmode and the chosen identity. An example uses +server.port 28015 +server.queryport 28017. Both use UDP and must differ. Keep RCON separate. Wait for Server startup complete, then save and quit.',
        'The server has exited and its own identity folder exists under server.'),
      step('Configure your server','Text editor · ECC profile wizard',
        'Create server/home1/cfg/server.cfg if needed, replacing home1 with your identity. Its startup values take priority over matching launch arguments. Check the map, identity, public name, slots and actual UDP ports.',
        'The configuration and launcher point to the same identity and port choices.'),
      create('Provisional test. Check the stable depot, -batchmode and permanent identity. Match both ports to the working server.'),
      step('Connect a licensed Rust client','ECC · Server Control → Rust',
        'Start once and wait for Server startup complete. On a licensed matching client open F1 and enter connect followed by the actual host and game port, for example connect 192.168.1.20:28015.',
        'The player enters the intended map and appears on the server. Test the query listing separately.')
    ]},
    ase:{title:'ARK Survival Evolved',source:'https://ark.wiki.gg/wiki/Dedicated_Server_Setup',provider:'Studio Wildcard · SteamCMD',launcher:'ShooterGame/Binaries/Win64/ShooterGameServer.exe',steps:[
      step('Confirm Evolved','Steam · Game library',
        'Confirm players own Survival Evolved and use compatible versions. Keep its saves separate. If Steam already installed the dedicated tool, skip the SteamCMD download and inspect the existing folder.',
        'The licensed client and chosen server edition both say Survival Evolved.'),
      cmd,depot('376030'),
      step('Locate the server binary','File Explorer',
        'Open ShooterGame/Binaries/Win64 in the Evolved folder. Select ShooterGameServer.exe. Avoid ShooterGame_BE.exe and ArkEGSLauncher.exe. Before a first test, protect existing worlds and use a separate clean installation.',
        'The Evolved server binary is present and its full path is known.'),
      step('Initialize the map','Terminal · Evolved server console',
        'In the clean Win64 folder, test ShooterGameServer.exe TheIsland?listen?Port=7777?QueryPort=27015. Check UDP 7777, adjacent 7778 and query 27015 on this build. After startup save the world and stop cleanly.',
        'The chosen map has saved under ShooterGame/Saved and the process has exited.'),
      step('Configure your server','Text editor · ECC profile wizard',
        'Build 21241282 shipped without ShooterGame/Saved. After initialization check GameUserSettings.ini and Game.ini under ShooterGame/Saved/Config/WindowsServer. If missing, check the active folder and startup logs. Never substitute Ascended files.',
        'The launcher uses the expected Evolved save and INI files.'),
      create('Provisional test. Confirm the Evolved map and game, peer and query ports. Leave Workshop IDs out until the base game works.'),
      step('Find the Evolved session','ECC · Server Control → ARK Survival Evolved',
        'Start once and wait for map readiness. From a licensed Evolved client check the Unofficial filter, refresh and search for the configured session. Check Steam query access separately from the game port.',
        'The player joins the correct Evolved world. Verify Workshop items separately afterward.')
    ]},
    asa:{title:'ARK Survival Ascended',source:'https://ark.wiki.gg/wiki/Dedicated_Server_Setup',provider:'Studio Wildcard · SteamCMD',launcher:'ShooterGame/Binaries/Win64/ArkAscendedServer.exe',steps:[
      step('Confirm Ascended','Game library · Platform settings',
        'Confirm Ascended client licenses, versions and platforms. Keep saves separate from Evolved. If the dedicated server is already installed, skip the SteamCMD download and inspect that installation.',
        'The licensed client and the selected server are both Survival Ascended.'),
      cmd,depot('2430930'),
      step('Locate the server binary','File Explorer',
        'Open ShooterGame/Binaries/Win64 in the Ascended folder. Select ArkAscendedServer.exe, not ArkAscended_BE.exe. Protect existing worlds and use a separate clean installation for the first test.',
        'The selected server executable belongs to the Ascended directory.'),
      step('Initialize the map','Terminal · Ascended server console',
        'From the clean Win64 folder, test ArkAscendedServer.exe TheIsland_WP?listen -port=7777. Confirm the game listener on this build. Leave out Evolved query settings. Wait for the map, save and stop cleanly.',
        'The Ascended world has saved and its process has closed.'),
      step('Configure your server','Text editor · ECC profile wizard',
        'Build 27817903 shipped without ShooterGame/Saved. After initialization check GameUserSettings.ini and Game.ini under ShooterGame/Saved/Config/WindowsServer. Check startup logs if missing. Never copy Evolved settings.',
        'The selected settings and saved world belong to the same Ascended instance.'),
      create('Provisional test. Confirm the Ascended map and player platform access. Leave CurseForge mod IDs out until the base game works.'),
      step('Find the Ascended session','ECC · Server Control → ARK Survival Ascended',
        'Start once and wait for the world. In a licensed matching client select Unofficial → Show Player Servers where available. Refresh, search for the actual session name and join. Verify build-specific filters if absent.',
        'Join the intended world first. For client mods use the in-game CurseForge menu. Check server mod IDs separately.')
    ]}
  }
})()
