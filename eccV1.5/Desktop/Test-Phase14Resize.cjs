'use strict'
// Offline Edge renderer only. Frame timings include Playwright input delivery.
const {chromium}=require('playwright'),fixture=require('./Test-Phase8Library.cjs')
const assert=require('node:assert/strict'),path=require('node:path')
const {pathToFileURL}=require('node:url')

;(async()=>{
  const software=process.argv.includes('--software')
  const browser=await chromium.launch({channel:'msedge',headless:true,args:['--disable-background-networking',...(software?['--disable-gpu']:[])]})
  try{
    const page=await browser.newPage({viewport:{width:1920,height:1080},offline:true,reducedMotion:'no-preference'})
    const errors=[],results=[]
    page.setDefaultTimeout(6000)
    page.on('pageerror',e=>errors.push(e.message))
    await page.route('**/*',r=>r.request().url().startsWith('file://')?r.continue():r.abort())
    await page.addInitScript(fixture)
    await page.goto(pathToFileURL(path.join(__dirname,'Web/index.html')).href)
    await page.waitForFunction(()=>window.eccProfilesLoaded===true)
    await page.evaluate(()=>{
      switchDesktop(profiles.find(p=>p.id==='mc'))
      window.toolRequest=async(_,profile,args)=>{
        if(profile.id!=='mc'||args.operation!=='Inspect')throw Error('Unexpected game tool request')
        return {result:{minecraft:{version:'1.2',loader:'Fabric',protectedPack:false,packName:''},
          files:Array.from({length:1450},(_,i)=>({kind:'mod',name:'Local '+i+'.jar',fileId:i,
            enabled:true,size:i+1,version:'1.'+i,origin:'manual',managed:false}))}}
      }
      openTool('Minecraft Mods')
    })
    const win=page.locator('.window[data-name="Minecraft Mods"]')
    const list=win.locator('.mv-list')
    await list.getByText(/Local \d+/).first().waitFor()
    await win.locator('canvas.mv-scene').waitFor({state:'attached'})
    await win.evaluate(w=>Promise.all(w.getAnimations().map(a=>a.finished)))
    const settle=()=>page.evaluate(()=>new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done()))))
    await settle()
    const original=await win.boundingBox()
    await page.evaluate(()=>{
      window.slowFrames=[]
      if(PerformanceObserver.supportedEntryTypes.includes('long-animation-frame')){
        new PerformanceObserver(entries=>{
          for(const f of entries.getEntries())slowFrames.push({start:f.startTime,ms:f.duration,
            render:f.renderStart?f.startTime+f.duration-f.renderStart:0,
            scripts:f.scripts.map(s=>[s.sourceFunctionName,s.duration])})
        }).observe({type:'long-animation-frame'})
      }
    })
    function check(actual,expected,label){
      for(const k of ['x','y','width','height'])
        assert(Math.abs(actual[k]-expected[k])<=1,label+' '+k+' expected '+expected[k]+' got '+actual[k])
    }
    for(const edge of ['e','s','w','n','se','nw','ne','sw']){
      const grip=win.locator('.resize-edge[data-edge="'+edge+'"]')
      const box=await grip.boundingBox()
      const x=Math.round(box.x+box.width/2),y=Math.round(box.y+box.height/2)
      const dx=edge.includes('w')?96:edge.includes('e')?-96:0
      const dy=edge.includes('n')?72:edge.includes('s')?-72:0
      await page.mouse.move(x,y)
      await grip.evaluate(handle=>{
        const stamps=window.resizeStamps=[]
        handle.addEventListener('pointerdown',()=>{
          let id
          function tick(t){stamps.push(t);id=requestAnimationFrame(tick)}
          id=requestAnimationFrame(tick)
          handle.addEventListener('lostpointercapture',()=>cancelAnimationFrame(id),{once:true})
        },{once:true})
      })
      await page.mouse.down()
      await page.mouse.move(x+dx,y+dy,{steps:24})
      await settle()
      check(await win.boundingBox(),{x:original.x+Math.max(dx,0),y:original.y+Math.max(dy,0),
        width:original.width-Math.abs(dx),height:original.height-Math.abs(dy)},edge+' held')
      await page.mouse.move(x,y,{steps:24})
      await page.mouse.up()
      await settle()
      check(await win.boundingBox(),original,edge+' released')
      assert.equal(await win.evaluate(w=>w.getAnimations().some(a=>a.animationName==='appear')),false)
      assert.equal(await win.evaluate(w=>w.classList.contains('is-dragging')),false)
      assert(await list.isVisible())
      const gaps=await page.evaluate(()=>resizeStamps.slice(1).map((t,i)=>t-resizeStamps[i]))
      assert(gaps.length>1,edge+' missing frames')
      const slow=gaps.flatMap((ms,i)=>ms>1000/60?[{i,ms}]:[])
      gaps.sort((a,b)=>a-b)
      results.push({edge,intervals:gaps.length,over16_67:gaps.filter(t=>t>1000/60).length,
        p95Ms:gaps[Math.ceil(gaps.length*.95)-1],maxMs:gaps.at(-1),slow})
    }
    const area=await page.locator('#desk').boundingBox()
    const title=await win.locator('.winhead').first().boundingBox()
    const start=await win.boundingBox()
    const x0=title.x+80, y0=title.y+title.height/2
    const dist=area.x+area.width-start.x-start.width>145?120:-120
    await page.mouse.move(x0,y0)
    await page.mouse.down()
    await page.evaluate(()=>{window.frameLog=[];window.finished=false;requestAnimationFrame(function capture(t){frameLog.push(t);if(!window.finished)requestAnimationFrame(capture)})})
    for(let pass=0;pass<4;pass++){
      await page.mouse.move(x0+dist,y0+30,{steps:70})
      assert(Math.abs((await win.boundingBox()).x-start.x-dist)<3)
      await page.mouse.move(x0,y0,{steps:70})
    }
    await page.mouse.up()
    await settle()
    const times=await page.evaluate(()=>{window.finished=true;return frameLog})
    const delta=times.slice(1).map((t,i)=>t-times[i])
    assert(delta.length>1,'free dragging needs frame samples')
    const drag={intervals:delta.length,over16_67:delta.filter(d=>d>1000/60).length,maxMs:Math.max(...delta)}
    check(await win.boundingBox(),start,'return to origin')
    const preview=page.locator('#desk .tile-preview > div').first()
    const y=area.y+area.height/2
    await page.evaluate(()=>{
      window.snapTimes=[]
      requestAnimationFrame(function sample(t){
        snapTimes.push(t)
        if(!window.snapFinished)requestAnimationFrame(sample)
      })
    })
    await page.mouse.move(title.x+80,title.y+title.height/2)
    await page.mouse.down()
    await page.mouse.move(area.x+5,y,{steps:6})
    await preview.waitFor()
    const left=await preview.boundingBox()
    assert(left.x<area.x+10,'left snap preview')
    await page.mouse.move(area.x+area.width-5,y,{steps:8})
    await settle()
    const right=await preview.boundingBox()
    assert(right.x>area.x+area.width*.45,'right snap preview')
    await page.mouse.up()
    await settle()
    await preview.waitFor({state:'detached'})
    check(await win.boundingBox(),right,'release matches right snap preview')
    const snapGaps=await page.evaluate(()=>{
      window.snapFinished=true
      return snapTimes.slice(1).map((t,i)=>t-snapTimes[i])
    })
    assert(snapGaps.length>1,'snap preview needs frame samples')
    const snapFrames={intervals:snapGaps.length,over16_67:snapGaps.filter(d=>d>1000/60).length,maxMs:Math.max(...snapGaps)}
    assert.deepEqual(errors,[])
    console.log(JSON.stringify({software,original,results,drag,snapFrames,snap:true,slowFrames:await page.evaluate(()=>slowFrames)}))
  }finally{await browser.close()}
})().catch(error=>{console.error(error);process.exitCode=1})
