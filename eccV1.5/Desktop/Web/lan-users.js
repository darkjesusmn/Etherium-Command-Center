'use strict'
;globalThis.eccScriptTrace?.('start','lan-users.js')
// The native bridge and the HTTPS account route both return the host's filtered view.
window.eccLanUsers=function(container,request,initial){
  const log=(level,text,ms)=>window.eccDiagnostic?.(level,'Browser users',text,ms)
  const panel=document.createElement('div')
  panel.className='lan-users'
  container.replaceChildren(panel)
  const add=(parent,tag,text='',cls='')=>{
    const n=document.createElement(tag)
    n.textContent=text
    n.className=cls
    parent.append(n)
    return n
  }
  const row=parent=>add(parent,'div','','lu-row')
  function button(parent,label,click,primary=false){
    const b=add(parent,'button',label,primary?'primary':'')
    b.type='button'
    b.onclick=click
    return b
  }
  function field(parent,label,type='text',value=''){
    const wrapper=add(parent,'label',label,type==='checkbox'?'lu-check':'lu-field')
    const control=add(wrapper,type==='select'?'select':'input')
    control.setAttribute('aria-label',label)
    if(type!=='select')control.type=type
    if(type==='checkbox')control.checked=!!value
    else control.value=value
    return control
  }
  function select(parent,label,values,value){
    const picker=field(parent,label,'select')
    for(const item of values)picker.add(new Option(item,item))
    if(values.includes(value))picker.value=value
    return picker
  }
  function effective(u){
    const owner=u.role==='Owner'
    const grants=u.profiles.map(id=>id+' · '+((u.overrides?.[id]??u.actions).join(', ')||'No actions'))
    const ecc=owner?'All servers and actions':u.role==='Viewer'||!u.profiles.length||!u.actions.length?'No server access':grants.join(' / ')
    return [u.role,u.disabled?'Disabled · No access':ecc,!u.disabled&&(owner||u.manageUsers)?'Manage users':'',
      !u.disabled&&u.tv?'TV (planned) · '+(u.libraries.join(', ')||'No libraries'):''].filter(Boolean).join(' · ')
  }
  let view
  function editor(op,targets=[],device){
    const create=op==='Create',bulk=op==='Bulk',defaults=op==='Defaults',bootstrap=create&&!view.hasOwner
    const user=targets[0],seed=bulk?{}:user||view.defaults||{}
    const dialog=add(panel,'dialog')
    dialog.onclose=()=>dialog.remove()
    const titles={Create:bootstrap?'Create the first owner':'Create user',Bulk:'Replace access for '+targets.length+' users',Defaults:'New account defaults',
      Edit:'Edit access',Remove:'Remove user',Revoke:device?'Revoke device':'Revoke all devices',Reset:'Reset password'}
    add(dialog,'h2',titles[op]+(user&&!bulk?' · '+user.username:''))
    const form=add(dialog,'form')
    const fields=add(form,'div','','lu-fields')
    let name,password,repeat,role,disabled,manage,tv,libraries,avatar,theme,compact
    const servers=[],actions=[],limits=[]
    let replace
    if(create){
      name=field(fields,'Username')
      Object.assign(name,{required:true,maxLength:48,pattern:'[a-zA-Z0-9._\\-]+',title:'Use letters A–Z, digits, periods, underscores or hyphens.',autocomplete:'off'})
    }
    if(create||op==='Reset'){
      password=field(fields,'New password (12–256 characters)','password')
      repeat=field(fields,'Confirm password','password')
      for(const p of [password,repeat])Object.assign(p,{required:true,minLength:12,maxLength:256,autocomplete:'new-password'})
      repeat.oninput=password.oninput=()=>repeat.setCustomValidity(password.value===repeat.value?'':'Passwords must match.')
    }
    if(op==='Remove')add(fields,'p','This permanently removes the account and revokes all its devices.')
    if(op==='Revoke')add(fields,'p','Sign-in will be required again on '+(device?.name||'all devices')+'.')
    if(defaults)add(fields,'p','Only new accounts use these defaults. Existing accounts keep their access.')
    if(bulk)add(fields,'p','Replace permissions for the selected users. Disabled status and personal preferences stay unchanged.')
    if(!bootstrap&&(create||bulk||defaults||op==='Edit')){
      const roles=['Observer','Moderator','Operator']
      if(view.isOwner||view.actorTv)roles.unshift('Viewer')
      if(view.isOwner){
        roles.push('Administrator')
        if(!defaults)roles.push('Owner')
      }
      const head=row(fields)
      role=select(head,'Role',roles,seed.role||'Observer')
      if(!bulk&&!defaults)disabled=field(head,'Disabled','checkbox',seed.disabled)
      manage=field(head,'Manage users','checkbox',seed.manageUsers)
      const scope=add(fields,'fieldset')
      add(scope,'legend','Assigned servers')
      const choices=row(scope)
      const prefixes=new Map(view.profiles.map(p=>[p.prefix,p.profile]))
      for(const id of seed.profiles||[])if(!prefixes.has(id))prefixes.set(id,'Unavailable')
      for(const [id,title] of prefixes)servers.push([id,field(choices,title+' ['+id+']','checkbox',seed.profiles?.includes(id))])
      if(!servers.length)add(choices,'span','No servers available.')
      const rights=add(fields,'fieldset')
      add(rights,'legend','Actions on assigned servers')
      const options=row(rights)
      const optional=['players','chat','commands','config','verify']
      for(const id of ['status','logs','start','stop','restart',...optional])actions.push([id,field(options,id,'checkbox',seed.actions?.includes(id))])
      add(options,'small','Commands allow server administration. Config allows gameplay edits. New permissions start off.')
      const hint=add(fields,'small')
      const restrictions=add(fields,'details')
      add(restrictions,'summary','Limit actions by server')
      if(bulk){
        replace=field(restrictions,'Replace all server limits for selected users','checkbox')
        add(restrictions,'small','Leave unchecked to retain existing limits. Check to replace them, including when adding servers.')
        replace.onchange=syncLimits
      }
      for(const [id,assigned] of servers){
        const group=add(restrictions,'fieldset')
        add(group,'legend',id)
        const restrict=field(group,'Limit '+id,'checkbox',!!seed.overrides?.[id])
        const line=row(group)
        const checks=actions.map(([key,c])=>{
          const box=field(line,key,'checkbox',seed.overrides?.[id]?.includes(key)??true)
          box.setAttribute('aria-label',id+' '+key)
          box.onchange=syncLimits
          return {key,c,box}
        })
        assigned.onchange=restrict.onchange=syncLimits
        limits.push({id,assigned,group,restrict,checks})
      }
      function syncLimits(){
        restrictions.hidden=scope.hidden||!servers.some(([,c])=>c.checked)
        for(const {assigned,group,restrict,checks,id} of limits){
          group.hidden=!assigned.checked||(bulk&&!replace.checked)
          const cap=view.actorOverrides?.[id]
          const capped=cap&&checks.some(({key,c})=>c.checked&&!cap.includes(key))
          if(capped)restrict.checked=true
          restrict.disabled=!!capped
          for(const {key,c,box} of checks){
            box.parentElement.hidden=!restrict.checked||!c.checked||c.disabled
            box.disabled=box.parentElement.hidden||(cap&&!cap.includes(key))||(key!=='status'&&!checks[0].box.checked)
            if((cap&&!cap.includes(key))||(key!=='status'&&!checks[0].box.checked))box.checked=false
          }
        }
      }
      const media=add(fields,'fieldset')
      media.hidden=!view.isOwner&&!view.actorTv
      add(media,'legend','Patch TV · planned access only')
      tv=field(media,'TV access','checkbox',seed.tv)
      libraries=field(media,'Library IDs (comma-separated)','text',(seed.libraries||[]).join(', '))
      if(!media.hidden&&!view.isOwner)add(media,'small','Assignable libraries · '+view.actorLibraries.join(', '))
      tv.onchange=()=>{libraries.disabled=!tv.checked}
      function permissions(reset){
        const viewer=role.value==='Viewer',owner=role.value==='Owner',admin=role.value==='Administrator'
        scope.hidden=rights.hidden=viewer||owner
        manage.parentElement.hidden=!admin
        if(reset)manage.checked=false
        for(const [id,c] of actions){
          c.parentElement.hidden=!view.isOwner&&!view.actorActions.includes(id)
          c.disabled=c.parentElement.hidden||(!['status','logs'].includes(id)&&!admin&&role.value!=='Operator'&&
            !(role.value==='Moderator'&&['players','chat'].includes(id)))
          if(reset||c.disabled)c.checked=!c.disabled&&!optional.includes(id)
        }
        tv.disabled=viewer
        if(viewer)tv.checked=true
        tv.onchange()
        hint.textContent=viewer?'TV only. No ECC access.':owner?'Full ECC and user management access.':'Choose servers and actions to allow. Empty selections grant no server access.'
      }
      function requireStatus(){
        for(const [,c] of actions.slice(1)){
          if(!actions[0][1].checked)c.checked=false
          c.disabled=!actions[0][1].checked||c.disabled
        }
        syncLimits()
      }
      for(const [,c] of actions.slice(1))c.onchange=syncLimits
      actions[0][1].onchange=()=>{permissions(false);requireStatus()}
      role.onchange=()=>{permissions(true);requireStatus()}
      permissions(bulk||!seed.actions)
      requireStatus()
    }
    if(create||defaults||op==='Edit'){
      const prefs=row(fields)
      avatar=field(prefs,'Avatar ID','text',seed.avatar||'user')
      Object.assign(avatar,{required:true,maxLength:32,pattern:'[A-Za-z0-9_\\-]+',title:'Letters, digits, underscores or hyphens.'})
      const suggestions=add(prefs,'datalist')
      suggestions.id='lu-avatars'
      avatar.setAttribute('list',suggestions.id)
      for(const id of ['user','fox','owl','wolf','star','moon'])add(suggestions,'option').value=id
      theme=select(prefs,'Theme',['ECC Original','Neon Black','Inferno','Discord','TeamSpeak','Mumble','Codex Dark','system','light','dark'],seed.theme)
      compact=field(prefs,'Compact layout','checkbox',seed.compact)
    }
    const preview=add(form,'div','','lu-preview')
    const status=add(form,'output')
    status.setAttribute('role','status')
    const buttons=row(form)
    button(buttons,'Cancel',()=>dialog.close())
    const back=button(buttons,'Back',()=>{
      reviewed=null
      preview.replaceChildren()
      status.textContent=''
      back.hidden=true
      fields.hidden=false
      apply.textContent='Preview changes'
    })
    back.hidden=true
    const apply=add(buttons,'button',bulk?'Preview changes':create?'Create':op==='Edit'?'Save access':defaults?'Save defaults':titles[op],'primary')
    apply.type='submit'
    const selected=items=>items.filter(([,c])=>c.checked&&!c.disabled).map(([id])=>id)
    function payload(){
      const data=bulk?{usernames:targets.map(u=>u.username)}:defaults?{}:{username:create?name.value:user.username}
      if(device)data.device=device.id
      if(password)data.password=password.value
      if(bootstrap)Object.assign(data,{role:'Owner',profiles:[]})
      if(role){
        const scoped=!['Owner','Viewer'].includes(role.value)
        Object.assign(data,{role:role.value,profiles:scoped?selected(servers):[],actions:scoped?selected(actions):[],
          manageUsers:role.value==='Administrator'&&manage.checked,tv:tv.checked,
          libraries:tv.checked?libraries.value.split(',').map(s=>s.trim()).filter(Boolean):[]})
        if(!bulk||replace.checked)data.overrides=Object.fromEntries(limits
          .filter(l=>data.profiles.includes(l.id)&&l.restrict.checked)
          .map(l=>[l.id,selected(l.checks.map(({key,box})=>[key,box]))]))
      }
      if(disabled)data.disabled=disabled.checked
      if(avatar)Object.assign(data,{avatar:avatar.value,theme:theme.value,compact:compact.checked})
      return data
    }
    let reviewed
    dialog.oncancel=e=>{if(form.inert)e.preventDefault()}
    form.onsubmit=async event=>{
      event.preventDefault()
      if(form.inert||!dialog.open)return
      const start=performance.now(),review=bulk&&!reviewed,operation=review?'Preview bulk edit':op
      form.inert=true
      status.textContent=review?'Checking effective permissions…':'Applying changes…'
      log('DEBUG','Requested '+operation)
      try{
        const data=reviewed||payload()
        const result=await request(op,'',review?{...data,preview:true}:data)
        if(!dialog.isConnected)return
        if(review){
          const proposed=new Map(result.users.map(u=>[u.username,u]))
          const lines=targets.map(u=>u.username+' · '+effective(u)+' → '+effective(proposed.get(u.username)))
          add(preview,'strong','Effective access after this change')
          for(const line of lines)add(preview,'p',line)
          status.textContent='All selected users will be signed out.'
          reviewed=data
          fields.hidden=true
          back.hidden=false
          apply.textContent='Apply changes'
          dialog.scrollTop=0
        }else{
          dialog.close()
          render(result)
        }
        log('CONTEXT','Completed '+operation)
      }catch(error){
        status.textContent=error?.message||'Could not confirm the change. Refresh to check access.'
        log('CONTEXT',review?'The access preview failed. No changes were submitted for approval.':'ECC could not confirm the account change. Review current access before submitting it again.');log('ERROR','Could not complete '+operation+'. Refresh Browser users and check the affected account permissions.')
      }finally{
        form.inert=false
        log('PERF',operation,performance.now()-start)
      }
    }
    dialog.showModal()
  }
  function render(result){
    view=result
    panel.replaceChildren()
    const tools=row(panel)
    button(tools,view.hasOwner?'Create user':'Create first owner',()=>editor('Create'),true)
    if(view.hasOwner&&view.canSetDefaults)button(tools,'New account defaults',()=>editor('Defaults'))
    if(!view.users.length)return
    const entries=[]
    const all=field(tools,'Select all','checkbox')
    const selected=()=>entries.filter(e=>e.check.checked).map(e=>e.user)
    const bulk=button(tools,'Bulk edit',()=>editor('Bulk',selected()))
    function selection(){
      const count=selected().length
      bulk.disabled=!count
      bulk.textContent='Bulk edit ('+count+')'
      all.checked=count===entries.length
      all.indeterminate=!!count&&!all.checked
    }
    all.onchange=()=>{for(const e of entries)e.check.checked=all.checked;selection()}
    for(const user of view.users){
      const account=add(panel,'div','','lu-account')
      const bar=row(account)
      const check=field(bar,user.username,'checkbox')
      entries.push({check,user})
      check.onchange=selection
      add(bar,'small',effective(user))
      const buttons=row(account)
      for(const [op,title] of [['Edit','Edit'],['Reset','Reset password'],['Remove','Remove']])button(buttons,title,()=>editor(op,[user]))
      const details=add(account,'details')
      add(details,'summary','Devices ('+user.devices.length+')')
      if(user.devices.length)button(details,'Revoke all',()=>editor('Revoke',[user]))
      for(const d of user.devices){
        const line=row(details)
        add(line,'span',d.name+(d.remember?' · Remembered':' · Temporary')+' · expires '+new Date(d.expires).toLocaleString())
        button(line,'Revoke',()=>editor('Revoke',[user],d))
      }
    }
    selection()
  }
  render(initial)
  return ()=>panel.remove()
}
;globalThis.eccScriptTrace?.('finish','lan-users.js')
