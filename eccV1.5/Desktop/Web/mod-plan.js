;globalThis.eccScriptTrace?.('start','mod-plan.js');
(() => {
  'use strict'
  // One profile/game per snapshot. Providers supply IDs, never inferred from
  // titles, filenames or URLs. This module has no installer or bridge commands.
  const list=value=>Array.isArray(value)?value:[]
  const text=value=>typeof value==='string'?value.trim():''
  function id(value){
    if(Number.isSafeInteger(value)&&value>=0)return String(value)
    return typeof value==='string'&&/^[a-zA-Z0-9_-][a-zA-Z0-9_.-]{0,127}$/.test(value)?value:''
  }
  function keyOf(value){
    const parts=text(value).split(':')
    return parts.length===2&&id(parts[0])&&id(parts[1])?parts[0].toLowerCase()+':'+parts[1]:''
  }
  function link(value){
    if(!text(value))return ''
    try{
      const url=new URL(text(value))
      if(url.protocol==='https:'&&!url.username&&!url.password&&!url.hash&&
         (!url.search||/^\?id=\d+$/.test(url.search)))return url.href
    }catch{}
    return ''
  }
  const reference=ref=>typeof ref==='string'?{key:keyOf(ref)}:{key:keyOf(ref?.key),fileId:id(ref?.fileId)}
  function fileInfo(raw){
    const file={fileId:id(raw?.fileId),version:text(raw?.version),side:text(raw?.side).toLowerCase(),
      gameVersions:list(raw?.gameVersions).map(text).filter(Boolean),
      loaders:list(raw?.loaders).map(v=>text(v).toLowerCase()).filter(Boolean),
      restricted:Boolean(raw?.restricted),invalid:Boolean(raw?.invalid)}
    for(const field of ['required','optional','conflicts']){
      const refs=raw?.[field]
      if(refs!==undefined&&!Array.isArray(refs))file.invalid=true
      file[field]=list(refs).map(value=>{
        const ref=reference(value)
        if(!ref.key||(value?.fileId!==undefined&&!ref.fileId))file.invalid=true
        return ref.fileId?ref:ref.key
      })
    }
    return file
  }
  function catalog(rows){
    const projects=new Map()
    for(const raw of list(rows)){
      const provider=id(raw?.provider).toLowerCase(),projectId=id(raw?.projectId)
      if(!provider||!projectId)continue
      const key=provider+':'+projectId
      if(projects.has(key)){projects.get(key).invalid=true;continue}
      const files=list(raw.files).map(fileInfo),local=raw.installed
      const installed=local==null?null:{fileId:id(local.fileId),version:text(local.version),
        manual:local.manual!==false,pack:Boolean(local.pack),enabled:local.enabled!==false}
      projects.set(key,{key,provider,projectId,name:text(raw.name),author:text(raw.author),
        category:text(raw.category),description:text(raw.description),cover:link(raw.cover),source:link(raw.source),
        downloads:Number.isSafeInteger(raw.downloads)&&raw.downloads>=0?raw.downloads:null,
        invalid:Boolean(raw.invalid)||new Set(files.map(f=>f.fileId)).size!==files.length,
        files,installed})
    }
    return projects
  }
  function log(level,message,elapsed=0){
    try{globalThis.eccDiagnostic?.(level,'Mod preview',message,elapsed)}catch{}
  }
  function normalize(rows){
    const start=performance.now(),result=Array.from(catalog(rows).values())
    log('DEBUG','Normalized '+result.length+' projects for one game.')
    if(result.length!==list(rows).length)log('ERROR','Some project identifiers were missing or duplicated. Check provider metadata.')
    log('PERF','Catalog normalization',performance.now()-start)
    return result
  }
  const messages={
    stopped:'Stop the server and verify its status before making changes.',
    action:'Choose a supported change.',
    missing:'Load the missing project and its dependencies from the provider.',
    invalid:'Resolve incomplete or duplicate identifiers and dependency metadata.',
    installed:'Already installed. Review the installed file before updating.',
    absent:'Refresh inventory to confirm which file is installed.',
    manual:'Review this manual installation or pack with its owner. Automatic changes are blocked.',
    file:'Choose an available file by its provider file ID.',
    version:'Verify the game version and find a supported release.',
    loader:'Check the active loader and select a matching release.',
    client:'Client-only files cannot be installed on the server.',
    restricted:'Automatic download unavailable. Follow the provider’s manual download instructions.',
    ambiguous:'Multiple compatible releases. Select an exact dependency file.',
    cycle:'Required or selected dependencies form a cycle.',
    conflict:'Resolve the conflict between enabled mods before proceeding.',
    pin:'Related projects require different files. Review their version requirements.',
    dependent:'Review dependent mods before disabling or removing this file.'
  }
  // Build once per inventory refresh. Rechecking optional choices should only
  // walk the selected dependencies and installed projects, even in a large catalog.
  function prepare(rows){
    const start=performance.now(),projects=catalog(rows),items=Array.from(projects.values())
    const installed=items.filter(p=>p.installed)
    log('DEBUG','Indexed '+items.length+' mod projects and '+installed.length+' installed records.')
    if(items.length!==list(rows).length)log('ERROR','Check missing or duplicate provider IDs before changing mods.')
    log('PERF','Catalog index',performance.now()-start)
    return {items,preview:(request={})=>resolve(projects,installed,request)}
  }
  function preview(rows,request={}){
    const start=performance.now(),projects=catalog(rows)
    return resolve(projects,projects.values(),request,start)
  }
  function resolve(projects,inventory,request,start=performance.now()){
    const root=keyOf(request.key),action=request.action
    const changes=[],issues=[],seen=new Set(),optional=new Set(),selected=new Set(list(request.optional).map(keyOf))
    const chosen=new Map(),visiting=new Set(),version=text(request.gameVersion),loader=text(request.loader).toLowerCase()
    log('DEBUG','Checking a read-only mod change preview.')
    function issue(code,key,related=''){
      const identity=[code,key,related].join('/')
      if(seen.has(identity))return
      seen.add(identity)
      issues.push({code,key,related,message:messages[code]})
    }
    function propose(project,file,operation){
      if(project.installed?.manual||project.installed?.pack)return issue('manual',project.key)
      changes.push({key:project.key,name:project.name,fileId:file.fileId,version:file.version,action:operation})
    }
    function incompatible(file){
      if(!file.fileId||file.invalid)return 'invalid'
      if(!version||!file.gameVersions.includes(version))return 'version'
      if(!loader||!file.loaders.includes(loader))return 'loader'
      if(file.side==='client'||file.side==='client-only')return 'client'
      return ''
    }
    function choose(project,ref){
      const {key,files,installed}=project
      // Reuse an installed dependency unless a different exact file is required.
      const fileId=ref.fileId||installed?.fileId
      if(fileId){
        const file=files.find(f=>f.fileId===fileId)
        if(!file)return issue('file',key)
        const reason=incompatible(file)
        if(reason)return issue(reason,key)
        return file
      }
      const candidates=files.filter(f=>!incompatible(f))
      if(!candidates.length)return issue(files.length?incompatible(files[0]):'file',key)
      const available=candidates.filter(f=>!f.restricted)
      if(!available.length)return issue('restricted',key)
      if(available.length!==1)return issue('ambiguous',key)
      return available[0]
    }
    if(request.stopped!==true)issue('stopped',root)
    const project=projects.get(root),local=project?.installed
    const removal=action==='disable'||action==='uninstall'
    if(!project)issue('missing',root)
    else if(project.invalid)issue('invalid',root)
    else if(!removal&&!['install','update','enable'].includes(action))issue('action',root)
    else if(action==='install'&&local)issue('installed',root)
    else if(action!=='install'&&!local?.fileId)issue('absent',root)
    else if(removal){
      if(action==='uninstall'||local.enabled)propose(project,local,action)
    }else if(action!=='enable'&&!id(request.fileId))issue('file',root)
    else{
      // Iterative postorder keeps dependencies first even on deep catalogs.
      const stack=[{key:root,fileId:action==='enable'?local.fileId:id(request.fileId)}]
      while(stack.length){
        const ref=stack.pop(),{key}=ref,p=projects.get(key),installed=p?.installed
        if(ref.finish){
          visiting.delete(key)
          const file=chosen.get(key)
          if(!installed)propose(p,file,'install')
          else{
            if(installed.fileId!==file.fileId)propose(p,file,'update')
            if(!installed.enabled&&(action==='enable'||key!==root))propose(p,file,'enable')
          }
          continue
        }
        if(visiting.has(key)){issue('cycle',key);continue}
        if(chosen.has(key)){
          if(ref.fileId&&chosen.get(key).fileId!==ref.fileId)issue('pin',key)
          continue
        }
        if(!p){issue('missing',key);continue}
        if(p.invalid||(installed&&!installed.fileId)){issue('invalid',key);continue}
        const file=choose(p,ref)
        if(!file)continue
        if(file.restricted&&installed?.fileId!==file.fileId){issue('restricted',key);continue}
        chosen.set(key,file)
        visiting.add(key)
        stack.push({key,finish:true})
        for(const value of file.optional){
          const dep=reference(value)
          optional.add(dep.key)
          if(selected.has(dep.key))stack.push(dep)
        }
        for(let i=file.required.length-1;i>=0;i--)stack.push(reference(file.required[i]))
      }
    }
    // Check both directions. An existing mod can declare a conflict or pin
    // even when the proposed release does not know about that mod.
    const active=new Map(chosen)
    for(const p of inventory){
      if(!p.installed||chosen.has(p.key)||(removal&&p.key===root))continue
      const file=p.files.find(f=>f.fileId&&f.fileId===p.installed.fileId)
      if(!file||file.invalid||p.invalid){issue('invalid',p.key);continue}
      if(p.installed.enabled)active.set(p.key,file)
      for(const value of file.required){
        const dep=reference(value)
        if(removal&&dep.key===root&&(action==='uninstall'||p.installed.enabled))issue('dependent',root,p.key)
        if(dep.fileId&&chosen.has(dep.key)&&chosen.get(dep.key).fileId!==dep.fileId)issue('pin',dep.key,p.key)
      }
    }
    for(const [key,file] of active){
      for(const value of file.conflicts){
        const dep=reference(value),target=active.get(dep.key)
        if(target&&(chosen.has(key)||chosen.has(dep.key))&&(!dep.fileId||target.fileId===dep.fileId))
          issue('conflict',key,dep.key)
      }
    }
    log('CONTEXT',changes.length+' proposed changes and '+issues.length+' blockers. No files changed.')
    if(issues.length)log('ERROR','Preview blocked. Review the listed requirements before retrying.')
    log('PERF','Dependency and conflict preview',performance.now()-start)
    return {changes,optional:Array.from(optional),issues,ok:issues.length===0,previewOnly:true}
  }
  const api=Object.freeze({normalize,prepare,preview})
  if(typeof module!=='undefined'&&module.exports)module.exports=api
  else globalThis.eccModPlan=api
})()
;globalThis.eccScriptTrace?.('finish','mod-plan.js');
