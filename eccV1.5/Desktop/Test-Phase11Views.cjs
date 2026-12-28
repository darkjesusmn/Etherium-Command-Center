'use strict'
// Real shell, synthetic accounts. Every browser request stays offline.
const {chromium}=require('playwright'),assert=require('node:assert/strict')
const path=require('node:path'),{pathToFileURL}=require('node:url')
;(async()=>{
  const channel=process.argv.includes('--chrome')?'chrome':'msedge'
  const b=await chromium.launch({channel,headless:true,args:['--disable-background-networking']})
  try{
    const page=await b.newPage({viewport:{width:1920,height:1080},offline:true})
    const errors=[]
    page.setDefaultTimeout(6000)
    page.on('pageerror',e=>{errors.push(e.message);console.error(e.message)})
    await page.addInitScript(require('./Test-Phase8Library.cjs'))
    await page.goto(pathToFileURL(path.join(__dirname,'Web/index.html')).href)
    await page.waitForFunction(()=>window.eccProfilesLoaded)
    await page.evaluate(()=>{
      const channel='123456789012345678'
      const replies=Array.from({length:1000},(_,i)=>({id:crypto.randomUUID(),enabled:true,trigger:'Topic '+i,
        match:'exact',response:'Sample '+i,cooldown:30,category:i%2?'News':'Help',roleIds:[],ai:false,embed:null,channelId:channel}))
      const settings={channelId:channel,channels:[{id:channel,replies:true}],replies,commandPrefix:'!'}
      window.demo={settingsRevision:'r1',settings,messages:[],connected:true,botName:'Patch',channelNames:{[channel]:'General'}}
      window.submissions=[]
      window.discordRequest=async(op,arg)=>{
        submissions.push({op,arg})
        if(op==='Save'){
          if(arg.expectedRevision!==demo.settingsRevision)throw Error('Stale')
          window.demo={...demo,settingsRevision:crypto.randomUUID(),settings:arg.settings}
        }
        return demo
      }
      acceptDiscord(demo)
      showDiscord()
      const entry={id:1,time:Date.now(),profile:'MC',level:'ERROR',area:'Server Control · Start for [MC]',detail:'Review the launcher.',count:7,history:[]}
      window.diagnosticsRequest=async(op,params)=>{
        if(op==='Incident'){
          if(params.id!==entry.id)throw Error('Wrong incident')
          entry.history.push({action:params.action,time:Date.now()})
          if(params.action==='acknowledge')entry.acknowledged=true
          if(params.action==='resolve')entry.resolved=true
          if(params.action==='reopen')entry.resolved=entry.acknowledged=false
        }
        return {writer:{pending:0,dropped:0,message:'Ready'},events:[entry],incidents:[entry]}
      }
      window.lanTask=(op,args)=>new Promise(resolve=>{
        const h=chrome.webview,id=crypto.randomUUID(),post=h.postMessage
        h.postMessage=m=>{
          if(m.op==='CheckWorkspace')h.dispatchEvent(new MessageEvent('message',{data:{...m,result:{allowed:m.workspace===id}}}))
          else if(m.type==='lan.result'&&m.id===id){h.postMessage=post;resolve(m.result)}else post(m)
        }
        h.dispatchEvent(new MessageEvent('message',{data:{type:'lan.dispatch',id,action:'workspace',prefix:'',expires:Date.now()+5000,
          revision:JSON.stringify({family:'integration',op,device:'sample',args})}}))
      })
    })
    const button=(s,t)=>s.getByRole('button',{name:t,exact:true})
    // Use the real Live Logs launcher and reply list, including global shell
    // handlers and styles. A background snapshot must preserve both drafts.
    const dialog=page.locator('dialog.edc-dialog[open]')
    async function checkSlots(){
      assert.ok(await page.evaluate(()=>eccDiscord.hasDraft()))
      await dialog.locator('[name=embedTitle]').fill('Keep this title')
      for(const slot of ['Thumbnail','Image']){
        await button(dialog,slot).click()
        await button(dialog,'Patch artwork').click()
      }
      await page.evaluate(()=>acceptDiscord(demo))
      await button(dialog,'Thumbnail').click()
      await button(dialog,'Remove').click()
      assert.equal(await dialog.locator('.ee-thumbnail img').getAttribute('src'),null)
      assert.match(await dialog.locator('.ee-image img').getAttribute('src'),/patch.png$/)
      assert.equal(await dialog.locator('[name=embedTitle]').inputValue(),'Keep this title')
      await button(dialog,'Cancel').click()
      await dialog.waitFor({state:'detached'})
      assert.equal(await page.evaluate(()=>eccDiscord.hasDraft()),false)
    }
    await page.locator('#message').fill('Original chat draft')
    await page.locator('#discordEmbed').click()
    await checkSlots()
    assert.equal(await page.locator('#message').inputValue(),'Original chat draft')
    await page.locator('#discordEmbed').click()
    await dialog.locator('[name=embedTitle]').fill('Old destination')
    await page.evaluate(()=>acceptDiscord({...demo,settingsRevision:'changed'}))
    await button(dialog,'Send embed').click()
    await dialog.getByText(/Discord settings changed/).waitFor()
    assert.equal(await dialog.locator('[name=embedTitle]').inputValue(),'Old destination')
    assert.equal(await page.evaluate(()=>submissions.filter(s=>s.op==='Send').length),0)
    await button(dialog,'Cancel').click()
    await page.evaluate(()=>acceptDiscord(demo))
    await button(page.locator('.edc-tabs'),'Manage Replies').click()
    const root=page.locator('.rl')
    await root.waitFor()
    assert.equal(await root.locator('.rl-row').count(),20)
    await button(root.locator('.rl-row').first(),'Edit').click()
    await dialog.getByLabel('Rich embed').check()
    await checkSlots()
    assert.equal(await page.evaluate(()=>submissions.some(x=>['Save','Send'].includes(x.op))),false)
    assert.ok(await button(root,'Add reply').isDisabled())
    await root.locator('.rl-bar input[type=search]').fill('Topic 999')
    await root.getByText('1–1 of 1',{exact:true}).waitFor()
    await root.locator('.rl-bar input[type=search]').fill('')
    await root.getByLabel('Category',{exact:true}).selectOption({label:'News'})
    await root.getByText('1–20 of 500',{exact:true}).waitFor()
    await root.getByLabel('Select filtered replies').check()
    await button(root,'Disable').click()
    await button(root,'Cancel').click()
    assert.equal(await page.evaluate(()=>submissions.some(x=>x.op==='Save')),false)
    await button(root,'Disable').click()
    await button(root,'Apply changes').click()
    await page.waitForFunction(()=>demo.settings.replies.filter(r=>!r.enabled).length===500)
    await root.getByText('1–20 of 1000',{exact:true}).waitFor()
    const input=root.locator('input[type=file]')
    const choose=bytes=>input.setInputFiles({name:'rules.json',mimeType:'application/json',buffer:Buffer.from(bytes)})
    await choose('{')
    await root.getByText(/Invalid JSON/).waitFor()
    const json=await page.evaluate(()=>{
      const rules=structuredClone(demo.settings.replies)
      rules[0].response='Updated from exported file'
      rules[0].id=rules[0].id.replaceAll('-','')
      return JSON.stringify({format:'ecc-replies-v1',rules})
    })
    await choose(json)
    await root.getByText(/1000 matching IDs/).waitFor()
    await root.getByLabel('Matching IDs').selectOption({index:1})
    await button(root,'Apply changes').click()
    await root.getByText('Updated from exported file').waitFor()
    assert.equal(await page.evaluate(()=>demo.settings.replies.length),1000)
    const result=await page.evaluate(async()=>{
      const rules=demo.settings.replies,first=rules[0],change={mode:'add',rules:[{...first,response:'Edited'}]}
      const skip=eccReplies.merge(rules,change),replacement=eccReplies.merge(rules,{...change,mode:'replace'})
      let refused=0
      for(const incoming of [[first,first],[{...first,id:crypto.randomUUID()}],[{...first,roleIds:['bad']}]]){
        try{eccReplies.merge(rules,{mode:'add',rules:incoming})}catch{refused++}
      }
      const visible=await lanTask('replies',{})
      const send={confirmed:true,revision:demo.settingsRevision,channelId:first.channelId,text:'Sample',
        embed:{title:'Demo',description:'',footer:'',color:'#123abc',fields:[],image:'upload',thumbnail:'patch'},attachments:{image:'QUJD'}}
      const sent=await lanTask('embed-send',send)
      const rejected=await lanTask('embed-send',{...send,attachments:{image:'QUJD',thumbnail:'QUJD'}})
      const batch={revision:demo.settingsRevision,confirmed:true,change:{mode:'disable',ids:[first.id]}}
      const saved=await lanTask('reply-batch',batch),stale=await lanTask('reply-batch',batch)
      return {skipped:skip[0]===first,changed:replacement[0].response,refused,total:visible.view?.rules?.length,
        sent:sent.ok,denied:!rejected.ok,count:submissions.filter(s=>s.op==='Send').length,saved:saved.ok,stale:!stale.ok}
    })
    assert.deepEqual(result,{skipped:true,changed:'Edited',refused:3,total:1000,sent:true,denied:true,count:1,saved:true,stale:true})
    await page.locator('#openJournal').click()
    const modal=page.locator('.ecc-journal')
    await button(modal,'Acknowledge').click()
    await modal.getByText('Acknowledged',{exact:true}).filter({visible:true}).first().waitFor()
    await button(modal,'Resolve').click()
    await modal.getByText('No incidents in this view.').waitFor()
    await button(modal,'History').click()
    assert.equal(await modal.locator('.ej-transition').count(),2)
    await button(modal,'Reopen').click()
    await modal.locator('.ej-transition').filter({hasText:'Reopened'}).waitFor()
    assert.equal(await modal.locator('.ej-transition').count(),3)
    await button(modal,'Notifications').click()
    await button(modal,'Acknowledge').waitFor()
    await button(modal,'Activity').click()
    assert.equal(await modal.locator('.ej-row').count(),1)
    await button(modal,'History').click()
    await button(modal,'Server Control').click()
    await page.waitForFunction(()=>sim.prefix==='MC'&&!desk.hidden&&!control.hidden)
    await page.evaluate(()=>{
      const host=chrome.webview,post=host.postMessage
      const servers=[{prefix:'HY',online:true,pid:1203,started:Date.now()-300000,login:{state:'Expired',text:'Expired fixture'}}]
      host.postMessage=m=>{
        if(m.type!=='server.status')return post(m)
        queueMicrotask(()=>host.dispatchEvent(new MessageEvent('message',{data:{ok:true,requestId:m.requestId,servers}})))
      }
      acceptServers(servers)
      window.diagnosticsRequest=async()=>({writer:{pending:0,dropped:0,message:'Ready'},events:[],incidents:[
        {id:2,time:Date.now(),profile:'HY',level:'WARN',area:'Server Control · Login for [HY]',detail:'Login expired.',count:1,history:[]}
      ]})
    })
    await page.locator('#openJournal').click()
    await modal.getByText('Login expired.').waitFor()
    assert.equal(await button(modal,'Server Login').count(),1,await modal.innerText())
    await button(modal,'Server Login').click()
    await page.locator('dialog.serverLogin[open]').getByText('Expired fixture').waitFor()
    assert.equal(await page.evaluate(()=>sim.prefix),'HY')
    assert.deepEqual(errors,[])
    console.log('PASS '+channel+' desktop manual and automated slot controls, drafts and cancellation, 1,000 rules, paging, search, category, 500 changes, conflict policies, LAN projection, stale revision, upload relay and Journal history, reopen and server login routing.')
  }finally{await b.close()}
})().catch(e=>{console.error(e);process.exitCode=1})
