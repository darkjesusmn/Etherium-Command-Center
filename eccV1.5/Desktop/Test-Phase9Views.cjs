'use strict'
// Real desktop views and synthetic worker data. No filesystem or provider calls by ECC.
const {chromium}=require('playwright')
const assert=require('node:assert/strict')
const path=require('node:path'),{pathToFileURL}=require('node:url')
const fixture=require('./Test-Phase8Library.cjs')
;(async()=>{
  const browser=await chromium.launch({channel:'msedge',headless:true,args:['--disable-background-networking']})
  try{
    const page=await browser.newPage({viewport:{width:1920,height:1080},offline:true})
    const errors=[]
    page.setDefaultTimeout(4500)
    page.on('pageerror',e=>errors.push(e.message))
    await page.route('**/*',route=>route.request().url().startsWith('file://')?route.continue():route.abort())
    await page.addInitScript(fixture)
    await page.goto(pathToFileURL(path.join(__dirname,'Web/index.html')).href)
    await page.waitForFunction(()=>window.eccProfilesLoaded===true)
    await page.evaluate(()=>{
      const host=document.createElement('section')
      host.id='modTest'
      host.className='content'
      host.style.cssText='position:fixed;inset:50px auto auto 60px;width:1430px;height:610px;z-index:99999;background:#081221;overflow:auto'
      document.body.append(host)
      const mc={files:Array.from({length:1450},(_,i)=>({name:'Fixture '+i+'.jar',kind:'mod',enabled:i%2===0,size:i+1}))}
      const hy={hytale:{},files:[{kind:'mod',fileId:'jar',name:'Forest.jar',version:'3',enabled:true,projectId:9,link:'Update avail'}]}
      const pz={pz:{complete:true,mods:[{name:'Farm',id:'farm',workshopId:'1234',subscribed:true,installed:false,versions:[]}],configPath:'fixture',configHash:'fixture'}}
      window.modCalls=[];window.requests=[]
      window.toolRequest=async(tool,p,args,progress)=>{
        modCalls.push(args.op||args.operation)
        if(args.operation==='Inspect')return {result:{mc,hy,pz}[p.id]}
        if(args.operation==='Mod'){
          requests.push(structuredClone(args))
          if(args.op==='Identify')return {result:{items:[]}}
          const kind=p.id==='mc'?'Minecraft':'Hytale'
          if(args.op==='History')return {result:{history:[
            {Id:'fixture',Kind:kind,Files:2,Status:'Installed',CanRestore:true,RestartRequired:true,CreatedUtc:'2026-01-01T01:02:03Z',
              Packages:[{ProjectId:14,FileId:2,Name:'Forest toolkit',Path:'mods/forest.jar'},{ProjectId:15,FileId:3,Name:'Explorer',Path:'mods/explorer.jar'}]},
            {Id:'pack',Kind:kind+'Pack',PackId:'99',Status:'Installed',Packages:[{ProjectId:99,FileId:20}]}
          ]}}
          if(args.op==='Restore')return {result:{message:'Restored.'}}
          if(args.op==='Search')return {result:{items:[{id:'9',name:'<img src=x>',summary:kind+' search result'}]}}
          if(args.op==='Versions')return {result:{name:'Example',versions:[{id:'2',name:'Test file',versions:['1.2'],available:true}]}}
          if(args.op==='Plan')return {result:{plan:{token:'fixture-token',ok:!window.blocked,issues:window.blocked?['Conflict with another mod']:[],
            destination:args.packs?'ECC-ServerPacks/9':'mods',changes:[{name:'Required library',version:'1.2',action:'Install',projectId:14,fileId:2}],
            optional:args.packs?[]:[{name:'Optional library',projectId:'15'}]}}}
          if(args.op==='Apply'){
            if(args.token!=='fixture-token'||!args.job)throw Error('Missing preview or job')
            progress({stage:'Downloading files 1/2'})
            return {result:{message:'Installed.'}}
          }
        }
        if(args.op==='Metadata')return {result:{items:[]}}
        if(args.op==='Search'&&p.id==='pz')return {result:{market:{page:1,total:0,more:false,items:[]}}}
        throw Error('Unexpected worker action')
      }
      window.mountMods=id=>{
        // Isolate the targeted status race from the shell's periodic fixture poll.
        const p={...profiles.find(p=>p.id===id),online:false,checked:true,unknown:false,tools:{}}
        window.activeProfile=p
        const title={mc:'Minecraft Mods',hy:'Hytale Mods',pz:'Mods & Workshop'}[id]
        if(!gameTools(id)[title])throw Error('Missing desktop icon')
        renderGameTool(host,title,p,()=>{})
      }
      mountMods('mc')
    })
    const host=page.locator('#modTest')
    const view=tab=>host.locator('.mv-tabs [data-tab="'+tab+'"]').click()
    const details=host.locator('.mv-details')
    const list=host.locator('.mv-list')
    await list.waitFor()
    await list.press('End')
    assert.match(await details.innerText(),/Fixture 1449\.jar/)
    assert(await host.locator('.mv-row').count()<24)
    await list.press('Home')
    const sample=await list.evaluate(async element=>{
      const ticks=[]
      for(let i=0;i<=130;i++){
        const tick=await new Promise(requestAnimationFrame)
        if(i>=10)ticks.push(tick)
        element.scrollTop+=32
      }
      const gaps=ticks.slice(1).map((t,i)=>t-ticks[i]).sort((a,b)=>a-b)
      return [gaps.length,gaps[113].toFixed(1),gaps.at(-1).toFixed(1),gaps.filter(t=>t>16.82).length]
    })
    console.log('Headless desktop mod scroll, intervals / p95 ms / maximum ms / over 16.82 ms',sample.join(' / '))
    const click=text=>host.getByText(text,{exact:true}).click()
    const requests=op=>page.evaluate(action=>window.requests.filter(x=>x.op===action),op)
    await view('Discover')
    assert.equal((await requests('Search')).at(-1).query,'')
    await click('Releases')
    await click('Review install')
    assert.equal((await requests('Plan')).length,0)
    await host.getByLabel('Exact game version').fill('1.2')
    await host.getByLabel('Mod loader').selectOption('Fabric')
    await click('Review install')
    assert.match(await host.innerText(),/Required library/)
    assert.equal((await requests('Apply')).length,0)
    await host.locator('.mv-plan input').check()
    assert.deepEqual((await requests('Plan')).at(-1).optional,['15'])
    await click('Confirm changes')
    const apply=(await requests('Apply')).at(-1)
    assert.deepEqual(apply.targets,[{projectId:'9',fileId:'2'}])
    assert.equal(apply.loader,'Fabric')
    assert.equal(apply.gameVersion,'1.2')
    assert.deepEqual(apply.optional,['15'])
    assert.equal(apply.token,'fixture-token')
    await click('Restore backup')
    assert.equal((await requests('Restore')).length,0)
    await click('Restore')
    assert.equal((await requests('Restore')).at(-1).transactionId,'fixture')
    await view('Updates')
    await page.evaluate(()=>window.blocked=true)
    await click('Review all updates')
    assert.match(await host.innerText(),/Conflict with another mod/)
    assert.ok(await host.getByText('Confirm changes',{exact:true}).isDisabled())
    assert.deepEqual((await requests('Plan')).at(-1).targets,[{projectId:'14'},{projectId:'15'}])
    await click('Back')
    await page.evaluate(()=>window.blocked=false)
    await click('Review update')
    assert.deepEqual((await requests('Plan')).at(-1).targets,[{projectId:'14'}])
    await page.evaluate(()=>window.activeProfile.online=true)
    await click('Confirm changes')
    assert.equal((await requests('Apply')).length,1)
    await page.evaluate(()=>window.activeProfile.online=false)
    await view('Discover')
    await host.getByLabel('Project type').selectOption('Server packs')
    await host.getByLabel('Search Minecraft on CurseForge').fill('https://www.curseforge.com/minecraft/modpacks/example')
    await click('Search')
    assert.equal((await requests('Search')).at(-1).packs,true)
    await click('Releases')
    await click('Review install')
    assert.match(await host.innerText(),/ECC-ServerPacks\/9/)
    await click('Confirm changes')
    assert.equal((await requests('Apply')).at(-1).packs,true)
    await page.evaluate(()=>mountMods('hy'))
    await host.locator('.mv-actions button').click()
    assert.equal(await host.locator('.gt-notes').count(),1)
    await host.getByText('Back',{exact:true}).click()
    await view('Downloads')
    assert.equal(await host.locator('input[type=file]').count(),1)
    await view('Updates')
    await host.locator('.mv-search').fill('Forest.jar')
    assert.match(await host.innerText(),/Update available/)
    await view('Discover')
    await host.getByLabel('Search Hytale on CurseForge').fill('forest')
    await host.getByText('Search',{exact:true}).click()
    await host.getByText('Hytale search result',{exact:true}).waitFor()
    assert.equal(await host.locator('img[src=x]').count(),0)
    await click('Releases')
    await host.getByLabel('Exact game version').fill('1.2')
    await click('Review install')
    assert.equal((await requests('Plan')).at(-1).loader,'Hytale')
    await click('Cancel')
    assert.equal((await requests('Apply')).length,2)
    await page.evaluate(()=>mountMods('pz'))
    await view('Downloads')
    assert.match(await host.innerText(),/1 subscribed Workshop/)
    await view('Updates')
    assert.match(await details.innerText(),/Steam manages/)
    await view('Discover')
    await host.getByLabel('Search Steam Workshop or enter item ID').waitFor()
    const calls=await page.evaluate(()=>modCalls)
    const lookups=await requests('Identify')
    assert(lookups.length>0&&lookups.every(x=>x.automatic===true&&!x.job&&!x.token))
    assert(calls.every(op=>['Inspect','Identify','Search','Metadata','Versions','Apply','Restore','Plan','History'].includes(op)))
    assert.deepEqual(errors,[])
    console.log('PASS offline Minecraft, Hytale and Zomboid views, dependency previews, stop gate, server packs, updates, recovery and escaped metadata')
  }finally{await browser.close()}
})().catch(e=>{console.error(e);process.exitCode=1})
