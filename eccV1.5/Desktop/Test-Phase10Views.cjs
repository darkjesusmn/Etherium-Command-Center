'use strict'
// Offline desktop fixture. Every non-file URL is intercepted, including valid cover URLs.
const {chromium}=require('playwright')
const assert=require('node:assert/strict')
const path=require('node:path'),{pathToFileURL}=require('node:url')
const fixture=require('./Test-Phase8Library.cjs')
const pixel=Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=','base64')
;(async()=>{
  const browser=await chromium.launch({channel:'msedge',headless:true,args:['--disable-background-networking']})
  try{
    const page=await browser.newPage({viewport:{width:1920,height:1080},offline:true,reducedMotion:'reduce'})
    const errors=[],images=[],denied=[]
    page.setDefaultTimeout(5000)
    page.on('pageerror',e=>errors.push(e.message))
    await page.route('**/*',route=>{
      const req=route.request(),url=req.url()
      if(url.startsWith('file://'))return route.continue()
      if(!/^https:\/\/(?:(?:media|mediafilez)\.forgecdn\.net\/avatars\/demo\/|files\.sp-mod\.com\/mods\/)\d+\.png$/.test(url)){
        denied.push(url)
        return route.abort()
      }
      images.push({url,referrer:req.headers().referer,type:req.resourceType()})
      if(url.endsWith('/3.png'))return route.abort()
      return route.fulfill({status:200,contentType:'image/png',body:pixel})
    })
    await page.addInitScript(fixture)
    await page.goto(pathToFileURL(path.join(__dirname,'Web/index.html')).href)
    await page.waitForFunction(()=>window.eccProfilesLoaded===true)
    await page.evaluate(()=>{
      const host=document.createElement('section')
      host.id='phase10'
      host.className='content'
      host.style.cssText='position:fixed;left:40px;top:42px;width:1460px;height:660px;z-index:99999;background:#081221;overflow:auto'
      document.body.append(host)
      window.jobs=[]
      window.manualJobs=[]
      Object.defineProperty(navigator,'clipboard',{value:{writeText:async value=>{window.copied=value}}})
      const sp={id:5,name:'Example Forge',description:'Forge teaser',author:'Forge author',category:'Quests',
        url:'https://sp-mod.com/mod/5/example',thumbnail:'https://files.sp-mod.com/mods/5.png',downloads:456}
      const listing=(id,game)=>({
        id:String(id),name:'Trail '+id,summary:'Example <script>description</script> '+id,author:'Author '+id,
        category:'Maps',downloads:100+id,source:id===2?'javascript:alert(1)':'https://www.curseforge.com/'+game+'/mods/trail-'+id,
        thumbnail:id===2?'https://media.forgecdn.net/avatars/%2e%2e/blocked.png':id===4?'https://files.sp-mod.com.evil.invalid/mods/4.png':
          'https://'+(id%2?'media':'mediafilez')+'.forgecdn.net/avatars/demo/'+id+'.png',
        gameVersions:['1.2'],loaders:[game==='hytale'?'Hytale':'Fabric'],side:id===2?'Client':'Both'
      })
      const versions=[{id:'20',name:'Server release',versions:['1.2'],available:true,side:'Both'},
        {id:'21',name:'Client release',versions:['1.2'],available:false,manual:true,side:'Client'},
        {id:'22',name:'Unavailable release',versions:['1.2'],available:false,side:'Server'},
        {id:'23',name:'Restricted release',versions:['1.2'],available:false,manual:true,side:'Server'}]
      window.toolRequest=async(_,profile,args,progress,files)=>{
        const {id}=profile
        jobs.push({id,...args})
        if(args.operation==='Inspect'){
          if(id==='mc')return {result:{minecraft:profile.mc,files:Array.from({length:1450},(_,i)=>({
            kind:'mod',name:'Local '+i+'.jar',fileId:i,enabled:i?i!==1:!profile.disabled,size:i+1,version:'1.'+i,origin:['managed','manual','pack','managed'][i]||'manual',
            managed:i===0||i===3,changed:i===3,projectId:i===0?'987':i===3?'989':null,providerFileId:i===0?'654':i===3?'655':null,packId:i===2?'Example Pack':null
          })).filter(row=>!profile.removed||row.fileId!==0)}}
          if(id==='hy')return {result:{hytale:{},files:[{fileId:'test',kind:'mod',name:'Forest.jar',enabled:true}]}}
          if(id==='pz')return {result:{pz:{complete:true,configPath:'fixture',configHash:'fixture',
            mods:[{name:'County',id:'county',workshopId:'1234',subscribed:true,installed:false,versions:[]}]}}}
        }
        if(args.operation==='PzMod'){
          if(args.op==='Metadata')return {result:{items:[]}}
          if(args.op==='Search')return {result:{market:{page:1,total:0,more:false,items:[]}}}
        }
        if(args.operation==='SptMod'){
          if(args.op==='List')return {result:{inventory:{installed:[
            {folder:'Example',scope:'Server',version:'1.0.0',receiptVerified:true,projectId:'5',enabled:true,canToggle:true,
              components:[{file:'Example.dll',version:'1.0.0',origin:'ProductVersion'}]},
            {folder:'DrakiaXYZ-BigBrain.dll',scope:'Headless',version:'1.0.0',searchName:'BigBrain',review:'Confirm the author manually.',enabled:true},
            {folder:'Fika',scope:'Headless',protected:true,enabled:true,canToggle:false}
          ],serverVersion:'4.0'},downloads:[]}}
          if(args.op==='Search')return {result:{forge:{items:[sp],more:false}}}
          if(args.op==='Versions')return {result:{forge:{...sp,description:'Forge full description',versions:[
            {id:6,version:'2',spt:'4.x',fika:'incompatible',required:[{id:3,name:'Toolkit'}],description:'Release details',restricted:true,reason:'Publisher blocked the file.'},
            {id:7,version:'1.2.0',spt:'4.x'}
          ]}}}
        }
        if(args.operation==='Mod'){
          if(args.op==='Search'&&profile.noKey)return {result:{items:[],needsKey:true}}
          if(args.op==='Manage'){
            if(profile.failToggle)throw Error('Dependent mod still enabled.')
            profile.disabled=args.action==='Disable'
            profile.removed=args.action==='Uninstall'
            return {result:{message:'Managed JAR changed.'}}
          }
          if(args.op==='History')return {result:{history:id!=='mc'?[]:[
            {Kind:'Minecraft',Status:'Installed',Packages:[
              {ProjectId:'987',FileId:'654',Name:'Local 0',State:profile.disabled?'Disabled':profile.removed?'Removed':'Enabled'},
              {ProjectId:'876',FileId:'543',Name:'Removed project',State:'Removed'}
            ]},
            {Kind:'Minecraft',Status:'Installed',Packages:[{ProjectId:'987',FileId:'1',Name:'Prior enabled'},{ProjectId:'876',FileId:'2',Name:'Prior removed'}]}
          ]}}
          if(args.op==='Search')return {result:{categories:[{id:21,name:'Maps'}],more:args.page<5,
            items:Array.from({length:25},(_,n)=>listing((args.page-1)*25+n+1,id==='hy'?'hytale':'minecraft'))}}
          if(args.op==='Versions')return {result:{name:'Trail 1',versions,comparison:args.packs?'Newer stable release listed.':''}}
          if(args.manual){
            manualJobs.push({op:args.op,id,fileCount:files?.length||0,fileObject:files?.[0] instanceof File,
              keys:Object.keys(args).sort(),target:args.targets[0],optional:args.optional,token:args.token})
            if(args.op==='Apply')return {result:{message:'Simulated apply.'}}
            if(args.op!=='Plan'||files?.length!==1||!(files[0] instanceof File))throw Error('Expected one selected JAR for preview.')
            if(await files[0].text()!=='synthetic-local-jar')throw Error('Selected checksum mismatch.')
            return {result:{plan:{ok:true,destination:'mods',token:'approved-'+args.optional.length,issues:[],
              optional:[{projectId:'50',name:'Extra'}],changes:[
                {name:'Trail 1',projectId:args.targets[0].projectId,fileId:23,version:'1.2',action:'update',manual:true,priorFileId:'10',
                  changelog:'Fixed <img src=x> and improved maps.',addedRequired:['70'],removedRequired:['40'],required:['70']},
                {name:'Toolkit',projectId:70,fileId:80,action:'update',priorFileId:'60',addedRequired:[],removedRequired:[]}
              ]}}}
          }
          if(args.op==='Plan')return {result:{plan:{ok:true,destination:args.packs?'ECC-ServerPacks/1':'mods',token:'synthetic',
            changes:[{name:'Trail 1',projectId:1,fileId:20,version:'1.2',action:'install',bytes:256,path:'trail.jar'}],issues:[],optional:[]}}}
        }
        throw Error('Unexpected operation')
      }
      window.show=(id,loader='Fabric',protectedPack=false)=>{
        const p=window.currentProfile={...profiles.find(profile=>profile.id===id),tools:{},online:false,checked:true,unknown:false,
          mc:{version:loader==='Unknown'?'':'1.2',loader,protectedPack,packName:protectedPack?'Demo Pack':'',
            packProjectId:protectedPack?'1':'',packFileId:protectedPack?'20':''}}
        renderGameTool(host,{mc:'Minecraft Mods',hy:'Hytale Mods',pz:'Mods & Workshop',spt:'SPT Mods'}[id],p,()=>{})
      }
    })
    const host=page.locator('#phase10'),details=host.locator('.mv-details'),list=host.locator('.mv-list')
    const click=name=>host.getByRole('button',{name,exact:true}).click()
    const show=async(...args)=>{
      await page.evaluate(args=>show(...args),args)
      await host.locator('.mv-tabs').waitFor()
      assert.deepEqual(await host.locator('.mv-tabs button').allTextContents(),['Installed','Discover','Downloads','Updates'])
    }
    const last=op=>page.evaluate(op=>jobs.filter(request=>request.op===op).at(-1),op)
    const image=()=>details.locator('.mv-thumb img').evaluate(img=>img.decode())
    const banner=async game=>{
      const canvas=details.locator('canvas.mv-scene')
      await canvas.waitFor({state:'attached'})
      assert.deepEqual(await canvas.evaluate(c=>[c.width,c.height]),game==='mc'?[1440,640]:[1400,600])
    }
    await show('pz')
    await click('Downloads')
    assert.match(await host.innerText(),/1 subscribed Workshop/)
    await click('Updates')
    assert.match(await details.innerText(),/Steam manages/)
    await banner('pz')
    await show('spt')
    await details.getByText(/Example\.dll/).waitFor()
    assert.match(await details.innerText(),/Receipt and entry points verified/)
    assert.equal(await page.evaluate(()=>jobs.some(j=>j.operation==='SptMod'&&j.op!=='List')),false)
    await click('Updates')
    assert.doesNotMatch(await list.innerText(),/Fika/)
    await click('Check releases')
    await list.getByText('Newer version').waitFor()
    assert.equal((await last('Versions')).modId,'5')
    await click('Back')
    await list.getByText('DrakiaXYZ-BigBrain.dll').click()
    assert.match(await details.innerText(),/Confirm the author manually/)
    await click('Find on Forge')
    await details.getByText(/Forge teaser/).waitFor()
    assert.equal((await last('Search')).query,'BigBrain')
    await click('Discover')
    await image()
    assert.match(await details.innerText(),/Forge author/)
    await banner('spt')
    await click('Releases')
    for(const label of ['Forge full description','Release details','Toolkit','incompatible','Publisher blocked the file.'])
      assert.ok((await details.innerText()).includes(label),label)
    assert.ok(await host.getByText('Download',{exact:true}).isDisabled())
    await show('hy')
    await click('Discover')
    await image()
    for(const label of ['Author 1','Example <script>description</script> 1','Maps','Hytale','Both','matching release','https://www.curseforge.com/hytale/mods/trail-1'])
      assert.ok((await details.innerText()).includes(label),label)
    assert.equal(await host.locator('script').count(),0)
    await banner('hy')
    const previousBanner=await details.locator('canvas.mv-scene').elementHandle()
    await list.press('ArrowDown')
    assert.ok(await previousBanner.evaluate(c=>c.isConnected))
    assert.equal(await details.locator('.mv-thumb img').count(),0)
    assert.equal(await details.getByText('Copy source URL').count(),0)
    await list.press('ArrowDown')
    await details.getByText('Cover unavailable').waitFor()
    await list.press('Home')
    await host.getByLabel('Provider category').selectOption('21')
    assert.equal((await last('Search')).categoryId,'21')
    await host.getByLabel('Exact game version').fill('1.2')
    await click('Filter releases')
    assert.equal((await last('Search')).loader,'Hytale')
    for(const expected of [50,75,100]){
      await list.evaluate(e=>e.scrollTop=e.scrollHeight)
      await page.waitForFunction(n=>document.querySelector('#phase10 .mv-row')?.getAttribute('aria-setsize')===String(n),expected)
    }
    await list.press('End')
    assert.ok(await host.locator('.mv-row').count()<24)
    assert.match(await details.innerText(),/Trail 100/)
    // End scrolls into the next page without dropping the first hundred projects.
    await page.waitForFunction(()=>document.querySelector('#phase10 .mv-row')?.getAttribute('aria-setsize')==='125')
    await list.press('ArrowDown')
    assert.match(await details.innerText(),/Trail 101/)
    await click('Filter releases')
    await click('Next')
    assert.equal((await last('Search')).page,2)
    for(let n=3;n<=5;n++)await click('Next')
    assert.equal((await last('Search')).page,5)
    await click('Releases')
    assert.equal((await last('Versions')).gameVersion,'1.2')
    await list.press('ArrowDown')
    assert.ok(await host.getByText('Review install',{exact:true}).isDisabled())
    assert.equal(await host.getByText('Choose local JAR').count(),0)
    await list.press('ArrowDown')
    assert.match(await details.innerText(),/Distribution unavailable/)
    assert.ok(await host.getByText('Review install',{exact:true}).isDisabled())
    assert.equal(await host.getByText('Choose local JAR').count(),0)
    await click('Copy publisher URL')
    assert.equal(await page.evaluate(()=>copied),'https://www.curseforge.com/hytale/mods/trail-101')
    await host.evaluate(node=>{node.style.width='590px';node.style.height='500px'})
    await list.press('Home')
    await list.press('Enter')
    assert.ok(await details.isVisible())
    assert.ok(await host.getByRole('button',{name:'Review install'}).isVisible())
    assert.ok(await host.evaluate(node=>node.scrollWidth<=node.clientWidth+1))
    await click('List')
    assert.ok(await list.isVisible())
    await host.evaluate(node=>{node.style.width='1460px';node.style.height='660px'})
    await show('mc')
    assert.match(await host.innerText(),/Minecraft 1\.2 · Fabric/)
    assert.match(await details.innerText(),/Verified project 987/)
    await banner('mc')
    await list.press('ArrowDown')
    assert.match(await details.innerText(),/Manual/)
    assert.match(await details.innerText(),/Disabled/)
    const management=details.getByRole('button',{name:/^(Enable|Disable|Uninstall)$/})
    assert.equal(await management.count(),0)
    await list.press('ArrowDown')
    assert.match(await details.innerText(),/Example Pack/)
    assert.equal(await management.count(),0)
    await list.press('ArrowDown')
    assert.equal(await management.count(),0)
    await list.press('Home')
    const stats=await list.evaluate(async node=>{
      const values=[]
      for(let i=0;i<=130;i++){
        const tick=await new Promise(requestAnimationFrame)
        if(i>=10)values.push(tick)
        node.scrollTop+=36
      }
      const gaps=values.slice(1).map((value,i)=>value-values[i]).sort((a,b)=>a-b)
      return [gaps.length,gaps[113].toFixed(1),gaps.at(-1).toFixed(1),gaps.filter(v=>v>16.82).length]
    })
    console.log('Phase 10 headless mod inventory · intervals / p95 ms / max ms / over 16.82 ms',stats.join(' / '))
    const combined=process.argv.includes('--discord-stress')
    if(process.argv.includes('--stress')||combined){
      // E02/G01. Run the actual offline matcher alongside catalog scrolling.
      // Feed synthetic message deltas separately through the normal shell bridge.
      let measuring=combined,runs=0
      const matcher=(async()=>{
        const exec=require('node:util').promisify(require('node:child_process').execFile)
        while(measuring){
          const {stdout}=await exec('powershell.exe',['-NoProfile','-NonInteractive','-File',
            path.join(__dirname,'Test-Phase11Rules.ps1'),'-Worker'],{windowsHide:true,timeout:45000})
          assert.match(stdout,/PASS - 3000 worker evaluations/)
          console.log(stdout.trim())
          runs++
        }
      })().catch(e=>e)
      let sample
      try{sample=await list.evaluate(async (node,combined)=>{
        const id='200000000000000002'
        let chat=0
        if(combined){
          const replies=Array.from({length:1000},(_,n)=>({id:crypto.randomUUID(),enabled:true,trigger:'rule-'+n,
            match:'exact',response:'sample',cooldown:30,roleIds:[]}))
          acceptDiscord({connected:true,settingsRevision:'fixture',settings:{channelId:id,channels:[{id,replies:true}],
            commandPrefix:'!',replies},messages:[],channelNames:{[id]:'Fixture'}})
          showLogs('Discord')
        }
        const host=node.closest('#phase10'),frames=[],inputs=[]
        const heap=()=>performance.memory?.usedJSHeapSize||0
        const startHeap=heap(),opened=performance.now()
        let lines=0,samples=0,peak=0,lastInput=0,next=opened
        while(performance.now()-opened<12000){
          const tick=await new Promise(requestAnimationFrame)
          frames.push(tick)
          if(lastInput){inputs.push(performance.now()-lastInput);lastInput=0}
          const i=frames.length
          peak=Math.max(peak,node.childElementCount?node.firstElementChild.childElementCount:0)
          if(i%60===0){
            lastInput=performance.now()
            node.dispatchEvent(new KeyboardEvent('keydown',{key:'PageDown',bubbles:true,cancelable:true}))
          }else node.scrollTop+=36
          if(tick>=next){
            const host={cpu:20+samples,ram:7,ramTotal:16,gpu:10,networkIn:2,networkOut:1,disks:[]}
            chrome.webview.dispatchEvent(new MessageEvent('message',{data:{type:'performance.sample',time:Date.now(),host}}))
            next+=500;samples++
          }
          if(i%6===0){
            appendServerLogs(Array.from({length:12},()=>({text:'Fixture log '+(++lines)})))
            if(combined)chrome.webview.dispatchEvent(new MessageEvent('message',{data:{type:'discord.delta',
              connected:true,status:'Connected',messages:Array.from({length:4},()=>({id:String(++chat),channelId:id,
                author:'Fixture',text:'Test '+chat,bot:chat%2===0,time:Date.now()}))}}))
          }
          if(i%120<36){
            host.style.width=(1300+Math.round(150*Math.cos(i/6)))+'px'
            host.style.height=(580+Math.round(70*Math.cos(i/6)))+'px'
            host.style.left=(60+Math.round(20*Math.sin(i/6)))+'px'
          }
        }
        Object.assign(host.style,{width:'1460px',height:'660px',left:'40px'})
        for(let n=0;n<60&&queuedRows.length;n++)await new Promise(requestAnimationFrame)
        const delta=frames.slice(1).map((v,i)=>v-frames[i]).sort((a,b)=>a-b)
        const duration=frames.at(-1)-frames[0]
        return {intervals:delta.length,fps:+(1000*delta.length/duration).toFixed(1),
          p95:delta[Math.ceil(delta.length*.95)-1],max:delta.at(-1),over16_67:delta.filter(v=>v>16.67).length,
          worstKeyToNextFrame:+Math.max(...inputs).toFixed(2),keys:inputs.length,
          peakMounted:peak,lines,samples,queued:queuedRows.length,chat,
          lastChat:combined?discordState.messages.at(-1)?.id:null,
          rules:combined?discordState.settings.replies.length:null,
          drops:calls.filter(e=>e.area==='LiveLogs'&&e.description?.includes('dropped')).length,
          heapDelta:heap()-startHeap}
      },combined)}finally{measuring=false}
      const failure=await matcher
      if(failure)throw failure
      console.log('Headless Edge synthetic scroll, keyboard, move, resize, samples and log bursts',JSON.stringify(sample))
      if(combined){
        assert.ok(runs&&sample.chat>100)
        assert.equal(sample.lastChat,String(sample.chat))
        assert.equal(sample.rules,1000)
      }
      assert.ok(sample.keys>0&&sample.peakMounted>0&&sample.peakMounted<24&&sample.samples>10)
      assert.equal(sample.queued+sample.drops,0)
    }
    await list.press('Home')
    await click('Disable')
    assert.match(await host.innerText(),/dependencies/)
    await click('Cancel')
    assert.equal(await last('Manage'),undefined)
    await click('Disable')
    await page.evaluate(()=>{currentProfile.online=true})
    await click('Disable')
    assert.equal(await last('Manage'),undefined)
    assert.ok(await details.getByText('Disable',{exact:true}).isDisabled())
    await page.evaluate(()=>{currentProfile.online=false;currentProfile.failToggle=true;document.querySelector('#phase10').refreshTool(currentProfile)})
    await click('Disable')
    await click('Disable')
    assert.match(await host.innerText(),/Dependent mod still enabled.*recovery in Downloads/)
    await page.evaluate(()=>{currentProfile.failToggle=false})
    await click('Installed')
    for(const action of ['Disable','Enable','Uninstall']){
      await click(action)
      await click(action)
      assert.deepEqual(await last('Manage'),{id:'mc',operation:'Mod',op:'Manage',action,projectId:'987',fileId:'654'})
      assert.match(await host.innerText(),/Install history & recovery/)
      await click('Updates')
      if(action==='Enable'){
        assert.equal(await host.locator('.mv-row').count(),1)
        assert.match(await details.innerText(),/Local 0/)
      }else assert.match(await host.innerText(),/No recorded projects/)
      await click('Installed')
    }
    assert.equal(await management.count(),0)
    assert.equal(await page.evaluate(()=>jobs.filter(j=>j.op==='Manage').length),4)
    const tracked=await page.evaluate(async()=>{
      let done
      const ops=window.eccOperations
      const job=ops.trackMod('MC','Mod','Manage',()=>new Promise(resolve=>{done=resolve}),crypto.randomUUID())
      const busy=!ops.idleForUpdate()
      done({ok:true,result:{}})
      await job
      return busy&&ops.idleForUpdate()
    })
    assert.ok(tracked)
    await click('Discover')
    assert.equal((await last('Search')).loader,'Fabric')
    await click('Releases')
    assert.equal((await last('Versions')).loader,'Fabric')
    await click('Review install')
    assert.match(await host.innerText(),/trail.jar/)
    await click('Cancel')
    for(const [loader,protectedPack,warning] of [['Vanilla',false,'Vanilla cannot load'],['Mixed',false,'Multiple loaders'],['Fabric',true,'Protected modpack']]){
      await show('mc',loader,protectedPack)
      assert.ok((await host.innerText()).includes(warning))
      assert.equal(await management.count(),0)
      await click('Discover')
      await click('Releases')
      assert.ok(await host.getByText('Review install',{exact:true}).isDisabled())
      await list.press('End')
      assert.ok(await host.getByText('Choose local JAR',{exact:true}).isDisabled())
    }
    await click('Back')
    await host.getByLabel('Project type').selectOption('Server packs')
    await click('Releases')
    await click('Review install in separate folder')
    assert.ok((await last('Plan')).packs)
    await click('Back')
    await list.press('End')
    assert.equal(await host.getByText('Choose local JAR').count(),0)
    await show('mc','Fabric',true)
    await page.evaluate(()=>{currentProfile.noKey=true})
    await click('Update modpack')
    await host.locator('details.gt-images[open]').waitFor()
    await page.evaluate(()=>{currentProfile.noKey=false})
    await click('Retry search')
    await host.getByText('Newer stable release listed.').waitFor()
    assert.equal((await last('Search')).query,'1')
    assert.equal((await last('Search')).packs,true)
    assert.equal((await last('Versions')).projectId,'1')
    assert.equal((await last('Versions')).packs,true)
    await show('mc','Unknown')
    await click('Discover')
    await click('Releases')
    await click('Review install')
    assert.match(await host.innerText(),/Enter the exact game version/)
    await host.getByLabel('Mod loader').selectOption('Quilt')
    await host.getByLabel('Exact game version').fill('1.2')
    await click('Review install')
    assert.equal((await last('Plan')).loader,'Quilt')
    assert.equal(await page.evaluate(()=>jobs.filter(j=>j.op==='Plan').length),3)
    assert.equal(await page.evaluate(()=>jobs.filter(j=>['Apply','Restore','Download','Install'].includes(j.op)).length),0)
    const pick=async(name,content='synthetic-local-jar')=>{
      const pending=page.waitForEvent('filechooser')
      await click('Choose local JAR')
      const picker=await pending
      assert.equal(picker.isMultiple(),false)
      await picker.setFiles({name,mimeType:'application/java-archive',buffer:Buffer.from(content)})
    }
    for(const game of ['hy','mc']){
      await show(game)
      await click('Discover')
      await click('Releases')
      if(game==='hy')await host.getByLabel('Exact game version').fill('1.2')
      await list.press('End')
      assert.match(await details.innerText(),/exact authorized JAR/)
      await pick('invalid.zip')
      assert.match(await host.innerText(),/Select one original JAR/)
      assert.equal(await page.evaluate(id=>manualJobs.filter(j=>j.id===id).length,game),0)
      await pick('incorrect.jar','mismatch')
      await host.getByText('Selected checksum mismatch.').waitFor()
      await list.press('End')
      await pick('publisher.jar')
      await host.getByText('Confirm changes').waitFor()
      const change=host.locator('.mv-plan')
      for(const field of ['Local JAR','File 10 → 23','New requirements · Toolkit','No longer required · Project 40','Changelog unavailable','Required dependencies unchanged'])
        assert.ok((await change.innerText()).includes(field),field)
      await change.getByText('Release changelog').click()
      assert.match(await change.innerText(),/Fixed <img src=x>/)
      assert.equal(await change.locator('img').count(),0)
      await change.locator('input[type=checkbox]').check()
      // Feedback may release the outer host while its controls stay inert.
      const optionalReady=()=>page.waitForFunction(()=>{
        const checked=document.querySelector('#phase10 .mv-plan input:checked')
        return checked&&!checked.closest('[inert]')
      })
      await optionalReady()
      assert.equal(await page.evaluate(id=>manualJobs.filter(j=>j.id===id&&j.op==='Apply').length,game),0)
      if(game==='hy'){
        // Simulate the server starting between the enabled state and click.
        // A periodic repaint can otherwise disable the button before dispatch.
        await page.evaluate(()=>{
          const apply=[...document.querySelectorAll('#phase10 button')].find(b=>b.textContent==='Confirm changes')
          if(!apply||apply.disabled)throw Error('Expected an enabled preview before the server state change')
          currentProfile.online=true
          apply.click()
        })
        await host.getByText(/Status changed. Stop the server and preview again/).waitFor()
        assert.equal(await page.evaluate(()=>manualJobs.filter(j=>j.op==='Apply').length),0)
        await page.evaluate(()=>{
          currentProfile.online=false
          document.querySelector('#phase10').refreshTool(currentProfile)
        })
        if(!await list.count())throw Error('Expected catalog after stop. '+(await host.innerText()).slice(0,650))
        await list.press('End')
        await pick('publisher.jar')
        await change.locator('input[type=checkbox]').check()
        await optionalReady()
      }
      await click('Confirm changes')
      await host.getByText(/Install history & recovery/).waitFor()
      const manual=await page.evaluate(id=>manualJobs.filter(j=>j.id===id),game)
      const apply=manual.at(-1)
      assert.equal(apply.op,'Apply')
      assert.equal(apply.token,'approved-1')
      assert.equal(apply.fileCount,0)
      assert.deepEqual(apply.optional,['50'])
      assert.deepEqual(apply.target,{projectId:'1',fileId:'23'})
      assert.ok(manual.slice(0,-1).every(j=>j.op==='Plan'&&j.fileObject&&j.fileCount===1))
      assert.ok(manual.every(j=>!j.keys.some(key=>/^(file|files|path|filePath|localPath)$/i.test(key))))
    }
    assert.doesNotMatch(await page.evaluate(()=>JSON.stringify({jobs,calls})),/publisher\.jar|incorrect\.jar|synthetic-local-jar/)
    assert.deepEqual(errors,[])
    assert.deepEqual(denied,[])
    for(const domain of ['media.forgecdn.net','mediafilez.forgecdn.net','files.sp-mod.com']){
      assert.ok(images.some(image=>new URL(image.url).hostname===domain),domain)
    }
    assert.ok(images.every(i=>!i.referrer&&i.type==='image'))
    console.log('PASS four managers, intercepted artwork, paging, filters, ownership, enable/disable/removal, recovery, manual JAR previews, optional re-plans, changelogs, dependency changes and stale stop. No external network or game writes.')
  }finally{await browser.close()}
})().catch(error=>{console.error(error);process.exitCode=1})
