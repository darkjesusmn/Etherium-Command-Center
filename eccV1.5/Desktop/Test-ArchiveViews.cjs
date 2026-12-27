'use strict'
const {chromium}=require('playwright')
const fs=require('node:fs'),assert=require('node:assert/strict')
const segment=(file,start,end)=>{
  const data=fs.readFileSync(__dirname+'/Web/'+file,'utf8')
  return data.slice(data.indexOf(start),data.indexOf(end,data.indexOf(start)))
}
async function run(){
  const browser=await chromium.launch({channel:'msedge',headless:true})
  try{
    const page=await browser.newPage()
    page.setDefaultTimeout(3000)
    page.on('pageerror',e=>console.error(e))
    await page.route('**/*',route=>route.fulfill({contentType:'text/html',body:'<main></main><section></section>'}))
    await page.goto('https://fixture.invalid/')
    await page.addScriptTag({content:segment('desktop.js','function logExplorer(','function closeTool(')+
      segment('settings.js','function diagnostics(','function verify(')+
      segment('settings.js','function action(','function notice(')})
    await page.evaluate(()=>{
      const date=new Date().toLocaleDateString('sv-SE')+' 12:00:00'
      const row={time:date,message:'<raw> warning',level:'WARN',prefix:'FIX',source:'A',text:'<raw> warning',serial:1}
      window.logs=[row,{...row,serial:2,prefix:'OTHER'}]
      window.addLine=()=>{logs.push({...row,serial:3});document.querySelector('#searchLogs').refresh()}
      window.node=(parent,tag,cls,text='')=>{const el=document.createElement(tag);el.textContent=text;parent.append(el);return el}
      window.health=()=>{}
      window.mib=n=>n+' bytes'
      window.eccPatch={ask:async()=>'yes'}
      let cancel
      window.diagnosticsRequest=async(op,payload,progress)=>{
        if(op==='ArchiveSearch'&&window.waitForCancel)
          return new Promise((resolve,reject)=>{cancel=id=>reject(Error(id===payload.job?'Search cancelled.':'Wrong job'))})
        if(op==='ArchiveSearch')return {rows:[row,row],fallback:2}
        if(op==='CancelJob')return cancel(payload.job)
        progress({done:1,total:2,bytes:1234})
        return new Promise(resolve=>{cancel=id=>resolve({message:id===payload.job?'Cancelled':'Wrong job'})})
      }
      logExplorer(document.querySelector('main'),{prefix:'FIX',name:'A',setup:{revision:'test'}})
      diagnostics(document.querySelector('section'))
    })
    const button=name=>page.getByRole('button',{name,exact:true})
    await button('Search archive').click()
    const rows=page.locator('.results button')
    assert.equal(await rows.count(),2)
    assert.equal(await page.locator('raw').count(),0)
    await page.evaluate(()=>addLine())
    assert.equal(await rows.count(),3)
    await button('Errors').click()
    assert.equal(await rows.count(),0)
    await button('Warnings').click()
    assert.equal(await rows.count(),3)
    await page.evaluate(()=>{logs.splice(2,1);document.querySelector('#searchLogs').refresh()})
    assert.equal(await rows.count(),2)
    await button('Live only').click()
    assert.equal(await rows.count(),1)
    await page.evaluate(()=>{window.waitForCancel=true})
    await button('Search archive').click()
    await button('Cancel search').click()
    await page.getByText('Search cancelled.',{exact:true}).waitFor()
    await button('Private ZIP').click()
    await page.getByText(/1 of 2 segments processed/).waitFor()
    await button('Cancel export').click()
    await page.getByText('Cancelled',{exact:true}).waitFor()
    console.log('PASS Edge archive overlap, repeated messages, safe text, profile/category filtering, live return, progress and cancel routing')
  }finally{await browser.close()}
}
run().catch(e=>{console.error(e);process.exitCode=1})
