;globalThis.eccScriptTrace?.('start','patch-dialogs.js');
// Use the original Patch portrait and the existing dialog handlers. The shell's
// operation owners still decide when a command, save or shutdown can proceed.
(() => {
  'use strict'
  const portrait=document.getElementById('shellPatch') || document.querySelector('header img')
  const server=document.getElementById('confirm')?.closest('dialog')
  const labels={info:'Review',warning:'Warning',error:'Error'}
  let serial=0
  const trace=(level,text,ms)=>window.eccDiagnostic?.(level,'Patch dialogs',text,ms)

  function decorate(panel,tone){
    const heading=panel.querySelector(':scope > h2')
    if(!heading)return
    let band=panel.querySelector(':scope > .patch-band')
    if(!band){
      band=document.createElement('div')
      band.className='patch-band'
      if(portrait?.src){
        const image=document.createElement('img')
        image.alt='Patch'
        image.width=image.height=48
        image.addEventListener('error',()=>image.remove(),{once:true})
        image.src=portrait.src
        band.append(image)
      }
      const name=document.createElement('span')
      name.textContent='Etherium Command Center'
      const severity=document.createElement('strong')
      severity.setAttribute('aria-hidden','true')
      band.append(name,severity)
      heading.before(band)
      if(!heading.id)heading.id='ecc-decision-'+(++serial)
      panel.setAttribute('aria-labelledby',heading.id)
      const copy=panel.querySelector(':scope > p')
      if(copy){
        if(!copy.id)copy.id=heading.id+'-message'
        panel.setAttribute('aria-describedby',copy.id)
      }
    }
    panel.dataset.patchTone=tone
    band.lastElementChild.textContent=labels[tone]
  }
  // The shared server prompt changes its text and action on each use. No
  // observers on the log stream or polling loops are needed to update it.
  document.addEventListener('beforetoggle',event=>{
    const panel=event.target
    if(event.newState!=='open'||!(panel instanceof HTMLDialogElement))return
    if(panel===server){
      const action=panel.querySelector('#confirm')?.textContent||''
      decorate(panel,/^(stop|restart)/i.test(action)?'warning':'info')
    }else if(panel.matches('.gs-dialog, .edc-dialog:not(.edc-large)')){
      decorate(panel,'warning')
    }else if(panel.id==='device'){
      decorate(panel,'info')
    }else if(panel.matches('.eo-editor')&&panel.querySelector('.eo-review')){
      decorate(panel,'warning')
    }
  },true)

  function ask({title,message,choices,tone,items}){
    const start=performance.now()
    trace('DEBUG','Preparing a Patch decision prompt.')
    const options=choices?.length?choices:[{value:'cancel',label:'Close'}]
    const severity=Object.hasOwn(labels,tone)?tone:options.some(c=>c.danger)?'warning':'info'
    const panel=document.createElement('dialog')
    panel.className='patch-decision'
    if(severity==='error')panel.setAttribute('role','alertdialog')
    const heading=document.createElement('h2')
    heading.textContent=title
    const copy=document.createElement('p')
    copy.textContent=message
    const form=document.createElement('form')
    form.method='dialog'
    if(items?.length){
      const files=document.createElement('textarea')
      files.readOnly=true
      files.setAttribute('aria-label','Files selected for archiving')
      files.rows=Math.min(items.length,8)
      files.style.cssText='width:100%;box-sizing:border-box;background:var(--palette-base,#080e22);color:var(--palette-text,#b9eaff);border:1px solid var(--palette-line,#38577a);border-radius:8px;padding:8px'
      files.value=items.join('\n')
      copy.append(document.createElement('br'),files)
    }
    panel.append(heading,copy,form)
    decorate(panel,severity)
    const safe=options.find(c=>c.value==='cancel'&&!c.danger) || options.find(c=>!c.danger)
    if(!safe){
      heading.tabIndex=-1
      heading.autofocus=true
    }
    for(const choice of options){
      const button=document.createElement('button')
      button.type='submit'
      button.textContent=choice.label
      button.value=choice.value
      if(choice.danger)button.className='patch-danger'
      else if(choice.value!=='cancel'||options.length===1)button.className='primary'
      button.autofocus=choice===safe
      form.append(button)
    }
    return new Promise(resolve=>{
      panel.returnValue='cancel'
      function finish(result){
        panel.onclose=null
        if(panel.open)panel.close(result)
        panel.remove()
        trace('DEBUG',result==='cancel'?'Dismissed Patch prompt.':'Returned selection for the caller to validate.')
        trace('CONTEXT',result==='cancel'?'Canceled the pending decision.':'Passed the decision to the requesting view.')
        trace('PERF','Prompt lifetime including operator response.',performance.now()-start)
        resolve(result)
      }
      // Closing a tray prompt may immediately hide the WebView. Complete the
      // decision before a throttled rendering tick can delay the close event.
      form.onsubmit=event=>{
        event.preventDefault()
        finish(event.submitter?.value||'cancel')
      }
      panel.oncancel=event=>{event.preventDefault();finish('cancel')}
      panel.onkeydown=event=>{
        if(event.key!=='Escape'||event.isComposing||event.defaultPrevented)return
        event.preventDefault()
        finish('cancel')
      }
      panel.onclose=()=>finish(panel.returnValue)
      document.body.append(panel)
      try{
        panel.showModal()
        // Never copy displayed paths, commands, profile data or errors to the trace.
        trace(severity==='error'?'ERROR':'CONTEXT','Opened a Patch '+severity+' prompt.')
        trace('PERF','Built and opened Patch prompt',performance.now()-start)
      }catch{
        panel.remove()
        trace('CONTEXT','ECC canceled the pending decision without receiving a selection.');trace('ERROR','Could not open the Patch prompt. Canceled the pending action. Close other dialogs and reopen the request.')
        trace('PERF','Failed prompt setup.',performance.now()-start)
        resolve('cancel')
      }
    })
  }
  window.eccPatch={ask,error:(title,message)=>ask({title,message,tone:'error'})}
})()

;globalThis.eccScriptTrace?.('finish','patch-dialogs.js');
