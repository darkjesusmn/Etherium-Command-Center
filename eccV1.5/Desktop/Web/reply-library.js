'use strict'
;globalThis.eccScriptTrace?.('start','reply-library.js')
;(()=>{
  const log=(level,message,ms)=>window.eccDiagnostic?.(level,'Discord replies',message,ms)
  const id=/^(?:[\da-f]{32}|[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12})$/i
  const keyOf=value=>value.replaceAll('-','').toLowerCase()
  const props=['id','enabled','trigger','match','response','cooldown','channelId','ai','embed','category','roleIds']
  function validate(row){
    const ok=(s,n)=>typeof s==='string'&&s.length<=n
    if(!row||typeof row.id!=='string'||!id.test(row.id)||Object.keys(row).some(k=>!props.includes(k))||typeof row.enabled!=='boolean'||
       !ok(row.trigger,120)||!row.trigger.trim()||!['exact','contains'].includes(row.match)||!ok(row.response,1800)||
       !Number.isInteger(row.cooldown)||row.cooldown<1||row.cooldown>86400||typeof row.ai!=='boolean'||
       row.channelId!=null&&row.channelId!==''&&!/^\d{15,20}$/.test(row.channelId)||!ok(row.category??'',64)||
       row.roleIds!=null&&(!Array.isArray(row.roleIds)||row.roleIds.length>32||new Set(row.roleIds).size!==row.roleIds.length||
       row.roleIds.some(r=>typeof r!=='string'||!/^\d{15,20}$/.test(r))))throw Error('Invalid rule. Check trigger, IDs, permissions and limits.')
    const e=row.embed
    if(!e){if(!row.response.trim())throw Error('A reply needs a message or an embed.');return}
    const fields=e.fields??[]
    if(Object.keys(e).some(k=>!['title','description','color','footer','thumbnail','image','fields'].includes(k))||
       !ok(e.title,256)||!ok(e.description,4096)||!ok(e.footer,2048)||!/^#[a-f0-9]{6}$/i.test(e.color)||
       ![e.thumbnail,e.image].every(x=>ok(x,1024)&&(!x||x==='patch'||/^https:\/\//i.test(x)))||
       !Array.isArray(fields)||fields.length>25||fields.some(f=>!f||Object.keys(f).some(k=>!['name','value','inline'].includes(k))||
       !ok(f.name,256)||!f.name.trim()||!ok(f.value,1024)||!f.value.trim()||typeof f.inline!=='boolean')||
       fields.reduce((n,f)=>n+f.name.length+f.value.length,e.title.length+e.description.length+e.footer.length)>6000)
      throw Error('Invalid rich embed. Check fields, media and character limits.')
  }
  function merge(existing,change){
    const {mode,ids,rules}=change
    const known=new Map(existing.filter(r=>!r.restricted).map(r=>[keyOf(r.id),r]))
    if(mode==='add'||mode==='replace'){
      if(!Array.isArray(rules)||!rules.length||rules.length>1000)throw Error('Choose between 1 and 1,000 rules.')
      const incoming=new Map()
      for(const rule of rules){
        validate(rule)
        const key=keyOf(rule.id)
        if(incoming.has(key))throw Error('Duplicate rule ID in file. No changes made.')
        incoming.set(key,rule)
      }
      const next=existing.map(r=>{
        if(r.restricted)return r
        const k=keyOf(r.id),replacement=incoming.get(k)
        incoming.delete(k)
        return mode==='replace'&&replacement?{...replacement,id:r.id}:r
      })
      if(next.length+incoming.size>1000)throw Error('Import would exceed 1,000 rules. Reduce the file or remove older rules.')
      return next.concat([...incoming.values()])
    }
    if(!['enable','disable','delete'].includes(mode)||!Array.isArray(ids)||!ids.length||ids.length>1000||
       ids.some(k=>typeof k!=='string'||!id.test(k)||!known.has(keyOf(k))))throw Error('Refresh the rule list before making changes.')
    const chosen=new Set(ids.map(keyOf))
    return existing.flatMap(r=>r.restricted||!chosen.has(keyOf(r.id))?[r]:mode==='delete'?[]:[{...r,enabled:mode==='enable'}])
  }
  function el(p,t,value,cls){const n=document.createElement(t);if(cls)n.className=cls;if(value)n.textContent=value;p.append(n);return n}
  function btn(p,label,click,cls){
    const b=el(p,'button',label,cls);b.type='button';b.onclick=click;return b
  }
  function mount(parent,{rules,targets,edit,remove,save,remote=false,nativeExport}){
    const start=performance.now()
    const root=el(parent,'section','','rl'),head=el(root,'div','','rl-bar')
    el(head,'strong','Custom triggers')
    el(head,'small',rules.length.toLocaleString('en-US')+' / 1,000 rules')
    const notice=el(root,'div','','rl-note')
    notice.setAttribute('role','status')
    const picker=el(head,'input');picker.type='file';picker.accept='.json,application/json';picker.hidden=true
    const items=rules.filter(r=>!r.restricted),chosen=new Set(),dest=new Map(targets.map(t=>[t.id,t.name]))
    const protectedCount=rules.length-items.length
    if(protectedCount)el(root,'small',protectedCount+' protected rules can only be reviewed on the desktop.')
    btn(head,'Import',()=>picker.click())
    btn(head,'Export',async()=>{
      const started=performance.now()
      root.inert=true
      try{
        const exported=chosen.size?items.filter(r=>chosen.has(r.id)):items
        if(nativeExport){
          const receipt=await nativeExport([...chosen])
          notice.textContent=receipt?.saved?'Exported '+exported.length+' custom replies.':'Export canceled.'
          return
        }
        const url=URL.createObjectURL(new Blob([JSON.stringify({format:'ecc-replies-v1',rules:exported})],{type:'application/json'}))
        const a=document.createElement('a');a.href=url;a.download='ECC-replies.json';a.click()
        setTimeout(()=>URL.revokeObjectURL(url),30000)
        notice.textContent='Prepared '+exported.length+' rules for download. Keep private replies in a safe location.'
        log('CONTEXT','Prepared a custom reply export without bot settings.')
      }catch{notice.textContent='Could not prepare the reply file.';log('ERROR','Reply export failed.')}
      finally{root.inert=false;log('PERF','Prepared reply export',performance.now()-started)}
    }).disabled=!items.length
    btn(head,'Add reply',()=>edit(),'primary').disabled=rules.length>=1000
    const bar=el(root,'div','','rl-bar')
    const search=el(bar,'input');search.type='search';search.placeholder='Search triggers and responses';search.setAttribute('aria-label',search.placeholder)
    function select(label,values){
      const s=el(bar,'select');s.setAttribute('aria-label',label)
      for(const v of values)el(s,'option',v)
      s.onchange=filter;return s
    }
    const category=select('Category',['All categories','Uncategorized',...new Set(items.map(r=>r.category).filter(Boolean).sort())])
    const state=select('Filter replies',['All replies','Active','Disabled','Rich embeds','AI','Role limited'])
    const bulk=el(root,'div','','rl-bar rl-bulk')
    const all=el(bulk,'input');all.type='checkbox';all.setAttribute('aria-label','Select filtered replies')
    const summary=el(bulk,'small'),buttons=[]
    let page=0,filtered=[],frame=0
    const review=el(root,'div','','rl-review');review.hidden=true
    const rows=el(root,'div','','rl-rows')
    const foot=el(root,'div','','rl-bar'),count=el(foot,'small')
    const prev=btn(foot,'Previous',()=>{page--;paint()}),next=btn(foot,'Next',()=>{page++;paint()})
    function confirm(change,description){
      review.replaceChildren();review.hidden=false
      el(review,'strong',description)
      const choices=el(review,'div','','rl-bar')
      if(change.mode==='add'){
        const mode=el(choices,'select');mode.setAttribute('aria-label','Matching IDs')
        el(mode,'option','Skip existing IDs');el(mode,'option','Replace matching IDs in place')
        mode.onchange=()=>change.mode=mode.selectedIndex?'replace':'add'
      }
      const info=el(review,'small')
      btn(choices,'Cancel',()=>{review.hidden=true;review.replaceChildren()})
      btn(choices,'Apply changes',async()=>{
        const clock=performance.now()
        root.inert=true
        try{
          const result=merge(rules,change)
          if(result.length===rules.length&&result.every((r,i)=>r===rules[i])){info.textContent='No changes. Review your selection or conflict policy.';return}
          log('DEBUG','Submitting reviewed changes to custom replies.')
          if(!await save(change,result))throw Error()
          log('CONTEXT','Saved reviewed changes to custom replies.')
          review.hidden=true;chosen.clear()
        }catch{info.textContent='Could not confirm the change. Check the current channel, roles, AI settings and revision before retrying.';log('ERROR','Could not apply reviewed reply changes.')}
        finally{root.inert=false;log('PERF','Saved reviewed replies',performance.now()-clock)}
      },'primary')
      review.scrollIntoView({block:'nearest'})
    }
    picker.onchange=async()=>{
      const file=picker.files[0];picker.value=''
      if(!file)return
      const clock=performance.now();log('DEBUG','Validating the selected reply import before review.')
      try{
        if(file.size>(remote?6:64)*1024*1024)throw Error(remote?'Use desktop ECC for imports over 6 MiB.':'Reply file exceeds 64 MiB.')
        const data=JSON.parse(await file.text())
        if(data?.format!=='ecc-replies-v1'||!Array.isArray(data.rules))throw Error('Choose an ECC reply export.')
        const change={mode:'add',rules:data.rules}
        const delta=merge(rules,change).length-rules.length
        log('DEBUG','Checked imported reply fields and IDs.')
        confirm(change,'Import '+delta+' new rules · '+(data.rules.length-delta)+' matching IDs. Existing order is preserved.');log('CONTEXT','Reply changes are ready for review. Nothing has been saved.')
      }catch(e){notice.textContent=e instanceof SyntaxError?'Invalid JSON. Choose an ECC reply export.':e.message;log('CONTEXT','ECC could not prepare this reply import. Saved replies were left unchanged.');log('ERROR','Rejected a reply import before saving. Check the validation message and choose an ECC reply export.')}
      finally{log('PERF','Validated reply import',performance.now()-clock)}
    }
    for(const action of ['Enable','Disable','Delete'])buttons.push(btn(bulk,action,()=>{
      confirm({mode:action.toLowerCase(),ids:[...chosen]},action+' '+chosen.size+' selected replies across all pages?'+(action==='Delete'?' This cannot be undone.':''))
    }))
    function selection(){
      summary.textContent=chosen.size+' selected · '+filtered.length+' matches'
      all.checked=!!filtered.length&&chosen.size===filtered.length
      all.indeterminate=!!chosen.size&&!all.checked
      all.disabled=!filtered.length
      for(const button of buttons)button.disabled=!chosen.size
    }
    all.onchange=()=>{chosen.clear();if(all.checked)for(const r of filtered)chosen.add(r.id);paint()}
    function paint(){
      const first=page*20,chunk=filtered.slice(first,first+20)
      rows.replaceChildren()
      for(const r of chunk){
        const row=el(rows,'div','','rl-row')
        const box=el(row,'input');box.type='checkbox';box.checked=chosen.has(r.id);box.setAttribute('aria-label','Select '+r.trigger)
        box.onchange=()=>{if(box.checked)chosen.add(r.id);else chosen.delete(r.id);selection()}
        const copy=el(row,'div')
        el(copy,'strong',r.trigger)
        el(copy,'small',r.response||r.embed?.title||'Rich embed')
        const meta=el(row,'div')
        el(meta,'span',[r.category||'Uncategorized',r.match,r.ai?'AI':'',r.embed?'Embed':'',r.roleIds?.length?'Roles':''].filter(Boolean).join(' · '))
        el(meta,'small',(r.channelId?dest.get(r.channelId)||'Missing channel':'All reply channels')+' · '+r.cooldown+'s')
        el(row,'b',r.enabled?'Active':'Off',r.enabled?'rl-on':'')
        btn(row,remote?'Edit reply':'Edit',()=>edit(r))
        btn(row,remote?'Delete reply':'Remove',()=>remove(r))
      }
      if(!chunk.length)el(rows,'p',rules.length?'No matching rules.':'Add your first custom trigger.')
      prev.disabled=!page;next.disabled=first+20>=filtered.length
      count.textContent=chunk.length?(first+1)+'–'+(first+chunk.length)+' of '+filtered.length:'0 rules'
      selection()
    }
    function filter(){
      const q=search.value.trim().toLowerCase(),i=category.selectedIndex,j=state.selectedIndex
      filtered=items.filter(r=>(!q||(r.trigger+' '+r.response+' '+(r.embed?.title||'')).toLowerCase().includes(q))&&
        (!i||(i===1?!r.category:r.category===category.value))&&[true,r.enabled,!r.enabled,r.embed,r.ai,r.roleIds?.length][j])
      chosen.clear();page=0;paint()
    }
    search.oninput=()=>{if(!frame)frame=requestAnimationFrame(()=>{frame=0;filter()})}
    filter()
    log('DEBUG','Rendered one page of custom rules.')
    log('PERF','Built reply library',performance.now()-start)
  }
  window.eccReplies={mount,merge,keyOf}
})()
;globalThis.eccScriptTrace?.('finish','reply-library.js')
