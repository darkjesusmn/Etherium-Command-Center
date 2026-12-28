'use strict'
// Local Edge fixture only. Intercept the WebView bridge before dispatching tools.
const assert=require('node:assert/strict')
const {chromium}=require('playwright')
const path=require('node:path'),{pathToFileURL}=require('node:url')
const fixture=require('./Test-Phase8Library.cjs')

;(async()=>{
  const browser=await chromium.launch({channel:'msedge',headless:true,args:['--disable-background-networking']})
  try{
    const page=await browser.newPage({viewport:{width:1600,height:1000},offline:true})
    const errors=[]
    page.on('pageerror',e=>errors.push(e.message))
    page.setDefaultTimeout(6000)
    await page.route('**/*',route=>route.request().url().startsWith('file://')?route.continue():route.abort())
    await page.addInitScript(fixture)
    await page.goto(pathToFileURL(path.join(__dirname,'Web/index.html')).href)
    await page.waitForFunction(()=>window.eccProfilesLoaded===true)
    await page.evaluate(()=>{
      const bridge=window.chrome.webview,original=bridge.postMessage
      const reply=data=>bridge.dispatchEvent(new MessageEvent('message',{data}))
      const pending=new Map()
      bridge.postMessage=packet=>{
        if(packet.type==='tools.cancel'){window.sentCancel=packet.job;return}
        if(packet.type==='server.operations'){
          const history=[{prefix:'MC',kind:'Restart',status:'Succeeded',message:'Existing event',time:Date.now()-10000}]
          return queueMicrotask(()=>reply({requestId:packet.requestId,result:{schedules:[],history}}))
        }
        if(packet.type!=='tools.game')return original(packet)
        pending.set(packet.profile.op,packet)
      }
      bridge.postMessageWithAdditionalObjects=(packet,files)=>{
        window.receivedFiles=files.length
        bridge.postMessage(packet)
      }
      window.exercise=async()=>{
        const ops=window.eccOperations,results=[],secret='private-fixture-123'
        const rows=()=>[...document.querySelectorAll('#operations .eo-row')].map(row=>row.textContent)
        const begin=(operation,op,files,job)=>{
          const prefix=operation==='SptMod'?'SPT':operation==='PzMod'?'PZ':'HY'
          return window.toolRequest('game',{prefix,setup:{revision:'test-'+prefix}},
            {operation,op,modId:secret,job},data=>{window.progressSeen=data.stage},files)
        }
        const finish=(op,data={ok:true,result:{message:secret}})=>{
          const packet=pending.get(op)
          if(packet.profile.profileRevision!=='test-'+packet.profile.prefix)throw Error('Lost profile revision')
          pending.delete(op)
          reply({requestId:packet.requestId,...data})
        }
        const history=()=>document.querySelectorAll('#operations .eo-tabs button')[2].click()
        const queue=()=>document.querySelectorAll('#operations .eo-tabs button')[0].click()
        const download=begin('SptMod','Download'),install=begin('SptMod','Install')
        results.push(!ops.idleForUpdate(),window.eccChangesPending(),rows().length===2,
          rows().every(text=>text.includes('Running')&&text.includes('Waiting for desktop confirmation.')),
          !document.querySelector('#operations .eo-row button'))
        const snapshot=ops.browserSnapshot()
        results.push(snapshot.filter(s=>s.action==='Maintenance').length===2,!JSON.stringify(snapshot).includes(secret))
        finish('Install')
        results.push((await install).result.message===secret,!ops.idleForUpdate(),rows().length===1)
        finish('Download')
        await download
        results.push(ops.idleForUpdate(),!window.eccChangesPending(),!rows().length)
        for(const [operation,actions] of [['SptMod',['Enable','Disable']],['PzMod',['Enable','Disable','Uninstall','Add','Import']]]){
          for(const op of actions){
            const job=begin(operation,op,op==='Import'?[new File(['x'],'fixture.zip')]:undefined)
            results.push(rows().length===1&&!ops.idleForUpdate())
            finish(op)
            await job
          }
        }
        results.push(window.receivedFiles===1)
        const failed=begin('PzMod','Add')
        finish('Add',{ok:false,error:secret})
        results.push(await failed.then(()=>false,e=>e.message===secret))
        const token=crypto.randomUUID()
        const cancelled=begin('SptMod','Install',undefined,token)
        reply({requestId:pending.get('Install').requestId,progress:{stage:'Preparing files 1/4'}})
        results.push(rows()[0].includes('Preparing files 1/4'))
        document.querySelector('#operations .eo-row button').click()
        results.push(window.sentCancel===token,rows()[0].includes('Cancellation requested'))
        finish('Install',{ok:false,result:{cancelled:true}})
        await cancelled
        for(const [operation,op] of [['SptMod','PreviewInstall'],['Mod','Plan'],['Mod','Apply'],['Mod','Restore']]){
          const job=begin(operation,op,undefined,op==='Restore'?undefined:crypto.randomUUID())
          const requestId=pending.get(op).requestId
          reply({requestId,progress:{stage:secret}})
          results.push(rows().length===1,!rows()[0].includes(secret))
          if(op==='Restore')results.push(!document.querySelector('#operations .eo-row button'))
          else{
            reply({requestId,progress:{stage:'Downloading files 1/3'}})
            results.push(rows()[0].includes('Downloading files 1/3'))
          }
          finish(op)
          await job
        }
        for(const [operation,op] of [['SptMod','Versions'],['PzMod','Search'],['PzMod','PreviewImport'],['Hytale','Toggle']]){
          const read=begin(operation,op)
          results.push(!rows().length)
          reply({requestId:pending.get(op).requestId,progress:{stage:secret}})
          finish(op)
          await read
        }
        results.push(window.progressSeen===secret)
        const lifecycle=ops.lifecycleJob('MC','Start')
        ops.hytale('HY','Toggle','Running')
        results.push(rows().length===2,!ops.idleForUpdate())
        lifecycle.finish('Cancelled','Existing lifecycle event')
        results.push(!ops.idleForUpdate())
        ops.hytale('HY','Toggle','Succeeded')
        results.push(ops.idleForUpdate())
        history()
        const events=rows()
        queue()
        return {results,events,logs:calls.filter(c=>c.area==='Operations'&&/^(?:(?:SPT|Zomboid) )?Mods ·/.test(c.description))}
      }
    })
    await page.locator('main>nav button').filter({hasText:'Operations'}).first().click()
    await page.waitForSelector('#operations .eo-empty')
    const {results,events,logs}=await page.evaluate(()=>window.exercise())
    assert.deepEqual(errors,[])
    assert.equal(results.indexOf(false),-1,'Failed queue assertion '+results.indexOf(false))
    assert.equal(events.filter(s=>/SPT Mods|Zomboid Mods/.test(s)).length,12)
    for(const re of [/Download.*Succeeded.*Archive saved/,/Install.*Succeeded.*Mod installed/,
      /PreviewInstall.*Succeeded.*Package preview/,/Plan.*Succeeded.*Preview ready/,/Apply.*Succeeded.*Changes applied/,/Restore.*Succeeded.*Backup restored/,
      /Add.*Succeeded.*next Steam-enabled start/,/Uninstall.*cache files were kept/,/Import.*Local mod import/,
      /Add.*Failed/,/Install.*Cancelled/,/Existing event/,/Existing lifecycle event/,/Hytale.*Toggle.*Succeeded/])
      assert(events.some(s=>re.test(s)),String(re))
    assert.doesNotMatch(JSON.stringify({events,logs}),/private-fixture-123|fixture\.zip/)
    assert.equal(logs.length,46)
    assert.equal(logs.filter(c=>c.level==='CONTEXT'&&c.description==='Zomboid Mods · Add did not return a confirmed result. The queue recorded the failed attempt.').length,1)
    assert.deepEqual(new Set(logs.map(c=>c.level)),new Set(['DEBUG','CONTEXT','ERROR','PERF']))
    assert(logs.filter(c=>c.level==='PERF').every(c=>Number.isFinite(c.durationMs)&&c.durationMs>=0))
    console.log('PASS offline Operations, 13 actions, failure, cancellation, overlap, history, update idleness and diagnostics')
  }finally{await browser.close()}
})().catch(error=>{console.error(error);process.exitCode=1})
