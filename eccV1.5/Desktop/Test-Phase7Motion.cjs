'use strict'
const {chromium}=require('playwright')
const path=require('node:path'),assert=require('node:assert/strict')
const {pathToFileURL}=require('node:url')
;(async()=>{
  const browser=await chromium.launch({channel:'msedge',headless:true,args:['--disable-background-networking']})
  try{
    const page=await browser.newPage({viewport:{width:1366,height:768}})
    await page.route('**/*',r=>r.request().url().startsWith('file://')?r.continue():r.abort())
    const errors=[],levels=new Set()
    page.on('pageerror',e=>errors.push(e.message))
    page.on('console',m=>{
      const level=m.text().match(/\[ECC\] (\w+) Navigation /)?.[1]
      if(level)levels.add(level)
    })
    page.setDefaultTimeout(5000)
    await page.goto(pathToFileURL(path.join(__dirname,'Web/index.html')).href)
    const button=name=>page.locator('main>nav button').filter({hasText:name}).first()
    const anim=()=>page.evaluate(()=>document.getAnimations().filter(x=>x.effect.getTiming().duration===210).length)
    await button('Operations').click()
    assert.equal(await anim(),0)
    await button('Settings').click()
    await page.click('[data-page=appearance]')
    const toggle=page.getByRole('button',{name:'Preview navigation motion'})
    assert.equal(await toggle.getAttribute('aria-pressed'),'false')
    await toggle.click()
    assert.equal(await toggle.getAttribute('aria-pressed'),'true')
    await button('Dashboard').click()
    await page.waitForTimeout(350)
    const state=await page.evaluate(async()=>{
      const logs=document.getElementById('logs')||document.getElementById('feed')
      const before=logs.getBoundingClientRect().top
      for(let i=0;i<16;i++){
        const b=i%2?opsNav:home
        b.focus()
        b.click()
        await Promise.resolve()
      }
      return [document.activeElement===opsNav,before===logs.getBoundingClientRect().top,
        document.querySelectorAll('nav [aria-current]').length,opsPage.hidden]
    })
    assert.deepEqual(state,[true,true,1,false])
    assert.equal(await anim(),2)
    await page.setViewportSize({width:1400,height:800})
    await page.waitForTimeout(70)
    assert.equal(await anim(),0)
    await page.emulateMedia({reducedMotion:'reduce'})
    await button('Dashboard').click()
    assert.equal(await anim(),0)
    await page.emulateMedia({reducedMotion:'no-preference'})
    await page.evaluate(()=>document.documentElement.classList.add('reduce-motion'))
    await button('Operations').click()
    assert.equal(await anim(),0)
    await page.evaluate(()=>{
      document.documentElement.classList.remove('reduce-motion')
      dashboard.animate=()=>{throw Error('Test animation failure')}
      home.click()
    })
    await page.waitForTimeout(60)
    assert(await page.isVisible('#dashboard'))
    assert.equal(await anim(),0)
    assert.deepEqual([...levels].sort(),['CONTEXT','DEBUG','ERROR','PERF'])
    assert.deepEqual(errors,[])
    await page.reload()
    assert.equal(await page.evaluate(()=>window.eccNavigation.enabled),false)
    console.log('PASS session opt-in, rapid switching, focus, anchored logs, resize, reduced motion, recovery and four diagnostic categories')
  }finally{await browser.close()}
})().catch(error=>{console.error(error);process.exitCode=1})
