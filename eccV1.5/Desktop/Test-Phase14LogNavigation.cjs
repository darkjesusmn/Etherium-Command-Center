'use strict'
// Offline Edge with real desktop rendering and the in-memory profile bridge.
const {chromium}=require('playwright'),fixture=require('./Test-Phase8Library.cjs')
const path=require('node:path'),assert=require('node:assert/strict')
const {pathToFileURL}=require('node:url')

;(async()=>{
  const browser=await chromium.launch({channel:'msedge',headless:true,args:['--disable-background-networking']})
  try{
    const page=await browser.newPage({offline:true,viewport:{width:1920,height:1080},reducedMotion:'reduce'})
    const errors=[],expected=[]
    page.on('pageerror',e=>errors.push(e.message))
    page.setDefaultTimeout(8000)
    await page.route('**/*',r=>r.request().url().startsWith('file:')?r.continue():r.abort())
    await page.addInitScript(fixture)
    await page.goto(pathToFileURL(path.join(__dirname,'Web/index.html')).href)
    await page.waitForFunction(()=>window.eccProfilesLoaded===true&&
      ['MC','PZ'].every(prefix=>profiles.some(p=>p.prefix===prefix&&logTabs.has(p.name))))
    const feed=page.locator('#feed'),latest=page.locator('#latestLog')
    const settle=()=>page.evaluate(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve()))))
    // Catch forced feed scrolls even when the scroll position did not change.
    const nav=await page.evaluate(async()=>{
      const scroll=Object.getOwnPropertyDescriptor(Element.prototype,'scrollTop')
      let writes=0
      const scenes=new Set()
      const checkTab=key=>{
        const active=document.querySelectorAll('#channels .selected')
        if(active.length!==1||active[0]!==logTabs.get(key))throw Error('Incorrect log tab after switching to '+key)
      }
      Object.defineProperty(feed,'scrollTop',{configurable:true,get(){return scroll.get.call(this)},
        set(value){writes++;scroll.set.call(this,value)}})
      try{
        for(let pass=0;pass<2;pass++)for(const profile of profiles){
          profile.nav.click()
          checkTab(logTabs.has(profile.name)?profile.name:'Program')
          const art=document.querySelector('#wallpaper').firstElementChild
          if(art instanceof HTMLImageElement)await art.decode()
          if(profile.id!=='mc'){
            if(art instanceof HTMLCanvasElement){
              if(art.width!==1400||art.height!==600)throw Error('Bad cached scene')
            }else if(!(art instanceof HTMLImageElement)||!art.naturalWidth)throw Error('Scene failed to load')
            if(art!==desktopScene(profile.id)&&!(art instanceof HTMLImageElement&&desktopScene(profile.id) instanceof HTMLCanvasElement))throw Error('Uncached scene')
            scenes.add(profile.id)
          }
          await new Promise(requestAnimationFrame)
          home.click()
          checkTab('Program')
          await new Promise(requestAnimationFrame)
        }
      }finally{delete feed.scrollTop}
      return {writes,scenes:scenes.size}
    })
    assert.deepEqual(nav,{writes:0,scenes:7})
    async function append(prefix,count){
      const batch=Array.from({length:count},(_,i)=>({prefix,text:'nav-test-'+prefix+'-'+(expected.length+i)}))
      expected.push(...batch)
      await page.evaluate(rows=>appendServerLogs(rows),batch)
      await page.waitForFunction(()=>!renderQueued&&!queuedRows.length)
      await settle()
    }
    async function check(prefix){
      await settle()
      const rows=expected.filter(r=>!prefix||r.prefix===prefix).map(r=>r.text)
      const visible=await feed.locator('.entry span').allTextContents()
      assert.deepEqual(visible.filter(s=>s.startsWith('nav-test-')),rows,prefix||'All')
      assert.equal(await latest.isHidden(),true)
      assert.ok(await feed.evaluate(el=>{
        const view=el.getBoundingClientRect(),last=el.querySelector('.log-block:last-child .entry:last-child').getBoundingClientRect()
        return Math.abs(el.scrollTop)<=1&&last.bottom<=view.bottom+1&&last.top>=view.top
      }),'Latest row should be visible in '+(prefix||'All'))
    }
    async function review(){
      await feed.hover()
      await page.mouse.wheel(0,-600)
      await latest.waitFor({state:'visible'})
      await settle()
      return feed.evaluate(el=>{
        const view=el.getBoundingClientRect()
        return [...el.querySelectorAll('.entry span')].find(node=>{
          const box=node.getBoundingClientRect()
          return box.top>=view.top&&box.bottom<=view.bottom
        }).textContent
      })
    }
    await page.evaluate(()=>profiles.find(p=>p.prefix==='MC').nav.click())
    await append('MC',120)
    await append('PZ',100)
    await append('MC',5)
    await check('MC')
    const anchor=await review()
    await append('MC',12)
    await append('PZ',7)
    assert.match(await latest.innerText(),/\b12 new\b/)
    await feed.getByText(anchor,{exact:true}).evaluate((node)=>{
      const box=node.getBoundingClientRect(),view=node.closest('#feed').getBoundingClientRect()
      if(box.bottom<=view.top||box.top>=view.bottom)throw Error('Reading position lost on arrival')
    })
    await latest.click()
    await check('MC')
    await append('MC',4)
    await check('MC')
    await review()
    await page.locator('#channels button').filter({hasText:'[PZ]'}).click()
    await check('PZ')
    await review()
    await page.locator('#channels button').filter({hasText:/^All$/}).click()
    await check()
    await review()
    await page.evaluate(()=>profiles.find(p=>p.prefix==='PZ').nav.click())
    await check('PZ')
    await review()
    await page.evaluate(()=>profiles.find(p=>p.prefix==='MC').nav.click())
    await check('MC')
    // A populated Program pane must show the latest line immediately on
    // dashboard return, then allow review all the way back to older blocks.
    await page.evaluate(()=>{
      home.click()
      for(let i=0;i<170;i++)record('program-tail-'+i,'DEBUG','Program')
      profiles.find(p=>p.prefix==='MC').nav.click()
      home.click()
      const last=feed.querySelector('.log-block:last-child .entry:last-child')
      const view=feed.getBoundingClientRect(),box=last.getBoundingClientRect()
      if(!last.textContent.endsWith('program-tail-169')||box.bottom>view.bottom+1||box.top<view.top)
        throw Error('Program tail missing on first dashboard layout '+JSON.stringify({tail:last.textContent.slice(-36),bottom:box.bottom,top:box.top,viewTop:view.top,viewBottom:view.bottom,scroll:feed.scrollTop}))
    })
    await settle()
    assert.equal(await feed.evaluate(el=>el.scrollTop),0)
    const first=feed.getByText('program-tail-0',{exact:true})
    await first.scrollIntoViewIfNeeded()
    await latest.waitFor({state:'visible'})
    await latest.click()
    assert.equal(await feed.evaluate(el=>el.scrollTop),0)
    await page.evaluate(()=>{
      const area='Global Settings · Save · request 11'
      // Health polls must not append a second copy and move the link under test.
      window.diagnosticsRequest=async op=>({writer:{message:'Fixture'},events:op!=='Journal'?[]:[
        {time:Date.now(),area,level:'ERROR',detail:'Draft refused.'},
        {time:Date.now(),area:area+'0',level:'ERROR',detail:'Different request.'}
      ]})
      appendEntry(area+' · Draft refused.','ERROR','Program','12:34:56')
    })
    const link=feed.locator('[data-journal-request]').last()
    for(const key of ['Enter','click']){
      if(key==='click')await link.click()
      else await link.press(key)
      const dialog=page.locator('.ecc-journal')
      await dialog.getByText('Draft refused.',{exact:true}).waitFor({timeout:3000})
      assert.equal(await dialog.getByText('Different request.').count(),0)
      await dialog.getByRole('button',{name:'Close',exact:true}).click()
    }
    assert.deepEqual(errors,[])
    console.log('PASS offline log navigation, matching Journal links, follow, review and retention across two profiles and All',expected.length)
  }finally{await browser.close()}
})().catch(error=>{console.error(error);process.exitCode=1})
