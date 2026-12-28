'use strict'
;globalThis.eccScriptTrace?.('start','embed-editor.js');
window.eccEmbedEditor=(()=>{
  const log=(level,message,start)=>window.eccDiagnostic?.(level,'Discord',message,start==null?undefined:performance.now()-start)
  function add(parent,tag,cls='',text=''){
    const el=document.createElement(tag)
    el.className=cls
    el.textContent=text
    parent.append(el)
    return el
  }
  function button(parent,label,fn,cls=''){
    const b=add(parent,'button',cls,label)
    b.type='button'
    b.onclick=fn
    return b
  }
  function check(parent,label,name,checked){
    const wrap=add(parent,'label','ee-check')
    const input=add(wrap,'input')
    input.type='checkbox'
    input.name=name
    input.checked=!!checked
    wrap.append(label)
    return input
  }
  // Inspect dimensions before asking the browser to decode an untrusted file.
  function imageType(buffer){
    const d=new DataView(buffer)
    const valid=(width,height)=>width>0&&height>0&&width<=4096&&height<=4096
    if(d.byteLength>=33&&d.getUint32(0)===0x89504e47&&d.getUint32(4)===0x0d0a1a0a&&
      d.getUint32(8)===13&&d.getUint32(12)===0x49484452&&valid(d.getUint32(16),d.getUint32(20)))return 'image/png'
    if(d.byteLength<12||d.getUint16(0)!==0xffd8)return ''
    let i=2
    while(i+9<d.byteLength&&d.getUint8(i++)===0xff){
      while(i<d.byteLength-9&&d.getUint8(i)===0xff)i++
      const marker=d.getUint8(i++),length=d.getUint16(i)
      if(length<2||i+length>d.byteLength||marker===0xda)break
      if([0xc0,0xc1,0xc2].includes(marker))
        return length>=8&&valid(d.getUint16(i+5),d.getUint16(i+3))?'image/jpeg':''
      i+=length
    }
    return ''
  }
  function mount(form,{initial,manual,response,botName,patch,channel,prefix,lan=false}){
    const start=performance.now()
    log('DEBUG','Opening embed editor.')
    form.classList.add('ee-form')
    form.autocomplete='off'
    const shell=add(form,'section','ee-shell')
    const bar=add(shell,'div','ee-bar')
    const enable=manual?null:check(bar,'Rich embed',lan?'rich':'hasEmbed',initial)
    const tally=add(bar,'small','ee-count')
    const toggle=button(bar,'Clean preview',()=>{
      if(!clean&&problem()){
        alert.textContent=problem()
        return
      }
      alert.textContent=''
      clean=!clean
      shell.classList.toggle('ee-clean',clean)
      for(const slot of card.querySelectorAll('.ee-slot')){
        slot.inert=clean
        slot.querySelector('.ee-choose').setAttribute('aria-expanded','false')
        slot.nextElementSibling.hidden=true
      }
      toggle.textContent=clean?'Edit message':'Clean preview'
      if(enable)enable.disabled=clean
      preview()
    })
    const alert=add(shell,'div','ee-alert')
    alert.setAttribute('role','alert')
    const message=add(shell,'div','ee-message')
    const identity=add(message,'div','ee-who')
    const avatar=add(identity,'img')
    avatar.alt=''
    avatar.src=patch
    add(identity,'strong','',botName||'ECC')
    add(identity,'span','','BOT')
    const destination=add(identity,'small')
    const target=form.elements.channelId
    const missingChannel=()=>target?.selectedIndex===-1
    let clean=false,frame=0
    const rows=new Set()
    function editable(parent,cls,label,name,limit,value,multiline=false,existing=null){
      const wrap=add(parent,'div','ee-copy '+cls)
      const input=existing||add(wrap,multiline?'textarea':'input')
      if(existing){
        const label=existing.parentElement
        wrap.append(existing)
        label.remove()
      }
      if(multiline)input.rows=1
      input.placeholder=label
      input.setAttribute('aria-label',label)
      input.name=name
      input.maxLength=limit
      input.value=value||''
      add(wrap,'div','ee-render')
      return input
    }
    editable(message,'ee-response',manual?'Message · optional':'Message or AI fallback','response',manual?2000:1800,response.value,true,response)
    const card=add(message,'div','ee-card')
    const accent=add(card,'input','ee-accent')
    accent.type='color'
    accent.name=lan?'color':'embedColor'
    accent.value=initial?.color||'#32eaff'
    accent.title='Accent color'
    accent.setAttribute('aria-label',accent.title)
    const heading=add(card,'div','ee-heading')
    const title=editable(heading,'ee-title','Title',lan?'title':'embedTitle',256,initial?.title)
    const desc=editable(heading,'ee-description','Description',lan?'description':'embedDescription',4096,initial?.description,true)
    // Each slot owns its picker and generation. A late file read cannot restore
    // a removed image, overwrite its replacement or affect another draft.
    function media(key,label){
      const slot=add(card,'div','ee-slot ee-'+key)
      const choose=button(slot,'',()=>{
        controls.hidden=!controls.hidden
        choose.setAttribute('aria-expanded',String(!controls.hidden))
      },'ee-choose')
      choose.setAttribute('aria-label',label)
      choose.setAttribute('aria-expanded','false')
      const guide=add(choose,'span','ee-guide',label)
      const img=add(choose,'img')
      img.alt=label
      const hint=add(choose,'span','ee-hint')
      const controls=add(card,'div','ee-controls ee-'+key+'-controls')
      controls.hidden=true
      const old=initial?.[key]||''
      let source=old&&old!=='patch'?'url':old,data='',serial=0,pending=false
      const patchButton=button(controls,'Patch artwork',()=>select('patch'))
      let upload
      if(manual){
        const picker=add(controls,'input')
        picker.type='file'
        picker.hidden=true
        picker.accept='image/png,image/jpeg'
        picker.setAttribute('aria-label','Upload '+label)
        upload=button(controls,'Upload',()=>picker.click())
        picker.onchange=()=>{
          const files=[...picker.files]
          picker.value=''
          if(files.length)load(files)
        }
        slot.ondragover=e=>{e.preventDefault();slot.classList.add('ee-drop')}
        slot.ondragleave=()=>slot.classList.remove('ee-drop')
        slot.ondrop=e=>{
          e.preventDefault()
          slot.classList.remove('ee-drop')
          if(!clean)load([...e.dataTransfer.files])
        }
      }
      const link=button(controls,'HTTPS image',()=>{select('url');url.focus()})
      const remove=button(controls,'Remove',()=>{url.value='';select('')})
      const url=add(controls,'input','ee-url')
      url.type='text'
      url.inputMode='url'
      url.name=key+'Url'
      url.maxLength=1024
      url.placeholder='https://…'
      url.setAttribute('aria-label',label+' HTTPS address')
      url.value=source==='url'?old:''
      if(manual)add(controls,'small','','Drop one PNG or JPEG on the '+label.toLowerCase()+' · up to 2 MiB and 4096 × 4096.')
      const error=add(controls,'div','ee-alert')
      error.setAttribute('role','alert')
      function paint(){
        const hasImage=source==='patch'||source==='upload'
        img.hidden=!hasImage
        if(hasImage)img.src=source==='patch'?patch:data
        else img.removeAttribute('src')
        hint.hidden=hasImage
        hint.textContent=source==='url'?'External '+key+' · visible in Discord':'+'
        slot.classList.toggle('ee-empty',!source)
        patchButton.setAttribute('aria-pressed',String(source==='patch'))
        link.setAttribute('aria-pressed',String(source==='url'))
        if(upload)upload.textContent=source==='upload'?'Replace':'Upload'
        remove.disabled=!source&&!pending
        url.hidden=url.disabled=source!=='url'
        choose.title=label+' · '+(pending?'Checking image…':source==='upload'?'Uploaded image':source==='patch'?'Patch artwork':source==='url'?'HTTPS image':'Choose artwork')
      }
      function select(next,bytes=''){
        ++serial
        pending=false
        source=next
        data=bytes
        error.textContent=alert.textContent=''
        paint()
        if(next!=='url'){
          controls.hidden=true
          choose.setAttribute('aria-expanded','false')
          choose.focus({preventScroll:true})
        }
        preview()
      }
      async function load(files){
        const id=++serial,start=performance.now()
        log('DEBUG','Checking a local embed image.')
        pending=true
        error.textContent='Checking image…'
        controls.hidden=false
        choose.setAttribute('aria-expanded','true')
        remove.disabled=false
        const stale=()=>id!==serial||!form.isConnected
        try{
          const [file]=files
          if(files.length!==1||!file.size||file.size>2097152)throw Error()
          const buffer=await file.arrayBuffer()
          if(stale())return
          const type=imageType(buffer)
          if(!type||file.type&&file.type!==type)throw Error()
          const bytes=await new Promise((resolve,reject)=>{
            const reader=new FileReader()
            reader.onload=()=>resolve(reader.result)
            reader.onerror=reader.onabort=reject
            reader.readAsDataURL(new Blob([buffer],{type}))
          })
          if(stale())return
          const probe=new Image()
          probe.src=bytes
          await probe.decode()
          if(stale())return
          if(probe.naturalWidth>4096||probe.naturalHeight>4096)throw Error()
          select('upload',bytes)
          log('CONTEXT','Local embed image ready for review.')
        }catch{
          if(stale())return
          pending=false
          paint()
          error.textContent='Could not replace '+key+'. Choose one valid PNG or JPEG up to 2 MiB and 4096 × 4096. Your draft is unchanged.'
          log('CONTEXT','The replacement image was rejected. Your current embed draft is unchanged.');log('ERROR','Rejected an invalid or unreadable embed image. Choose one PNG or JPEG up to 2 MiB and 4096 × 4096 pixels.')
        }finally{log('PERF','Checked local embed image',start)}
      }
      paint()
      return {
        value:()=>source==='url'?url.value.trim():source,
        attachment:()=>source==='upload'?data.slice(data.indexOf(',')+1):'',
        problem(){
          if(pending)return 'Wait for the '+key+' to finish loading.'
          if(source==='url'){
            try{const u=new URL(url.value.trim());if(u.protocol==='https:'&&!u.username&&!u.password)return ''}catch{}
            return 'Enter a valid HTTPS address without credentials for the '+key+' or remove it.'
          }
          return ''
        }
      }
    }
    const thumb=media('thumbnail','Thumbnail')
    const fields=add(card,'div','ee-fields')
    const more=button(card,'Add field',()=>{append()?.focus();preview()},'ee-more')
    function append(old={}){
      if(rows.size>=25)return
      const row=add(fields,'div','ee-field')
      const name=editable(row,'ee-fieldname','Field name','fieldName',256,old.name)
      const value=editable(row,'ee-fieldvalue','Field value','fieldValue',1024,old.value,true)
      const tools=add(row,'div','ee-tools')
      const inline=check(tools,'Inline','inline',old.inline)
      inline.onchange=()=>row.classList.toggle('ee-inline',inline.checked)
      inline.onchange()
      const get=()=>({name:name.value.trim(),value:value.value.trim(),inline:inline.checked})
      rows.add(get)
      button(tools,'Remove field',()=>{rows.delete(get);row.remove();more.disabled=false;preview();more.focus()})
      more.disabled=rows.size===25
      return name
    }
    for(const row of initial?.fields||[])append(row)
    const image=media('image','Image')
    const footer=editable(card,'ee-footer','Footer',lan?'footer':'embedFooter',2048,initial?.footer)
    function read(){
      if(enable&&!enable.checked)return null
      return {title:title.value.trim(),description:desc.value.trim(),color:accent.value,footer:footer.value.trim(),
        thumbnail:thumb.value(),image:image.value(),fields:[...rows].map(get=>get())}
    }
    function attachments(){
      const thumbnail=thumb.attachment(),art=image.attachment()
      return thumbnail||art?{attachments:{...(thumbnail&&{thumbnail}),...(art&&{image:art})}}:{}
    }
    const count=e=>e.title.length+e.description.length+e.footer.length+e.fields.reduce((n,f)=>n+f.name.length+f.value.length,0)
    const roleIds=()=>form.elements.roleIds?.value.trim()?form.elements.roleIds.value.split(',').map(v=>v.trim()):[]
    function problem(){
      const e=read()
      const roles=roleIds()
      // A deleted trigger channel leaves selectedIndex at -1. Its empty value
      // must never silently widen an existing rule to every reply channel.
      if(missingChannel())return manual?'Choose an available destination.':'The saved channel is unavailable. Choose a trigger channel before saving.'
      if(roles.length>32||roles.some(id=>!/^\d{15,20}$/.test(id))||new Set(roles).size!==roles.length)
        return 'Enter up to 32 distinct role IDs of 15 to 20 digits, separated by commas.'
      if(response.value.length>response.maxLength)return 'Shorten the message to '+response.maxLength+' characters.'
      if(!e)return ''
      const issue=thumb.problem()||image.problem()
      if(issue)return issue
      if(!count(e)&&!e.thumbnail&&!e.image)return 'Add embed content before sending or saving.'
      if(e.fields.some(f=>!f.name||!f.value))return 'Enter a name and value for each field.'
      if(count(e)>6000)return 'Shorten the embed text to 6,000 characters.'
      return ''
    }
    function preview(){
      const e=read()
      card.hidden=!e
      card.style.setProperty('--ee-accent',accent.value)
      destination.textContent=missingChannel()?'Channel unavailable':channel()
      tally.textContent=clean?(manual?'':'Sample values'):response.value.length+' / '+response.maxLength+(e?' · Embed '+count(e)+' / 6000':'')
      if(clean){
        const values={user:'Player',channel:form.elements.channelId?.value||destination.textContent,prefix:prefix||'!',server:'Server ID',bot:botName||'ECC'}
        for(const wrap of message.querySelectorAll('.ee-copy')){
          const value=wrap.firstElementChild.value.trim()
          wrap.lastElementChild.textContent=manual?value:value.replace(/\{(user|channel|prefix|server|bot)\}/gi,(_,key)=>values[key.toLowerCase()])
        }
      }
    }
    form.addEventListener('input',()=>{
      alert.textContent=''
      if(!frame)frame=requestAnimationFrame(()=>{frame=0;if(form.isConnected)preview()})
    })
    form.addEventListener('change',preview)
    for(const event of ['dragover','drop'])form.addEventListener(event,e=>{if(e.dataTransfer.types.includes('Files'))e.preventDefault()})
    preview()
    log('CONTEXT',manual?'Opened manual embed.':'Opened automated reply.')
    log('PERF','Prepared embed controls',start)
    return {read,validate:problem,preview,attachments,roleIds}
  }
  return mount
})()
;globalThis.eccScriptTrace?.('finish','embed-editor.js');
