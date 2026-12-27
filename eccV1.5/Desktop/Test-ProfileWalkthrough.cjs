// Disposable, offline browser preview. No Steam, server or desktop host access.
const assert=require('node:assert/strict')
const {pathToFileURL}=require('node:url')
const {chromium}=require('playwright')
async function test(){
  const browser=await chromium.launch({channel:'msedge',headless:true})
  try{
    const page=await browser.newPage({viewport:{width:1440,height:900}})
    page.setDefaultTimeout(4000)
    const errors=[]
    page.on('pageerror',error=>errors.push(error.message))
    await page.route(/^https?:/,route=>route.abort())
    await page.goto(pathToFileURL(__dirname+'/Web/index.html').href)
    await page.evaluate(()=>openProfileWizard(true))
    const cases=[
      ['Valheim','valheim.exe','valheim_server.exe','Ctrl+C'],
      ['7 Days to Die','7DaysToDie.exe','7DaysToDieServer.exe','serverconfig.xml'],
      ['Palworld','Palworld.exe','PalServer.exe','DefaultPalWorldSettings.ini'],
      ['Satisfactory','FactoryGame.exe','FactoryServer.exe','WindowsServer'],
      ['Project Zomboid','ProjectZomboid64.exe','StartServer64.bat','servertest.ini']
    ]
    const guide=page.locator('#setupForm .setupGuide')
    const next=page.locator('#profileWizard button[type=submit]')
    for(const [name,client,server,term] of cases){
      await page.locator('.wGames').getByText(name,{exact:true}).click()
      await next.click()
      const text=await guide.innerText()
      await guide.getByText('Walk me through it').click()
      assert.equal(await guide.locator('li:visible').count(),1)
      await guide.getByText('Next step').click()
      assert.match(await guide.locator('li:visible').innerText(),/Steam/)
      await guide.getByText('Previous step').click()
      assert.match(await guide.locator('li:visible').innerText(),/clean/)
      await guide.getByText('Show all steps').click()
      if(name==='Palworld')assert(text.includes('Pal\\Saved\\Config\\WindowsServer\\PalWorldSettings.ini'))
      if(name==='Satisfactory')assert(text.includes('FactoryGame\\Saved\\Config\\WindowsServer'))
      if(name==='Project Zomboid')assert(text.includes('%USERPROFILE%\\Zomboid\\Server'))
      for(const part of ['Library','Tools',name+' Dedicated Server','Install','Browse local files','Play',term])assert(text.includes(part),name+' '+part)
      assert(await guide.locator('input[readonly]').count())
      const result=await page.evaluate(([client,server])=>{
        const scan=files=>detectServer(files.map(name=>({webkitRelativePath:'game/'+name})))
        return [scan([client]).problem,scan([client,server]).launcher]
      },[client,server])
      assert.match(result[0],/player client/)
      assert.equal(result[1],server)
      await next.click()
      const file=page.locator('#setupForm [name=executable]')
      await file.fill('Folder\\'+client.toUpperCase())
      assert.match(await file.evaluate(el=>el.validationMessage),/player client/)
      await next.click()
      assert(await file.isVisible())
      await file.fill(server)
      assert(await file.evaluate(el=>el.checkValidity()))
      await page.click('#prev')
      await page.click('#prev')
    }
    for(const [client,server] of [['MinecraftLauncher.exe','server.jar'],['HytaleClient.exe','Server/HytaleServer.jar'],
      ['SPT.Launcher.exe','SPT_Runtime/SPT.Server.exe'],['EscapeFromTarkov.exe','SPT.Server.exe'],
      ['Terraria.exe','TerrariaServer.exe'],['RustClient.exe','RustDedicated.exe'],
      ['ShooterGame.exe','ShooterGameServer.exe'],['ArkAscended.exe','ArkAscendedServer.exe']]){
      const result=await page.evaluate(([client,server])=>{
        const scan=files=>detectServer(files.map(name=>({webkitRelativePath:'game/'+name})))
        return [clientLaunchProblem(client),scan([client]).problem,scan([client,server]).launcher]
      },[client,server])
      assert.match(result[0],/player client/)
      assert.match(result[1],/player client/)
      assert.equal(result[2],server)
    }
    for(const name of ['Minecraft','Hytale','SPT / Tushanka','Terraria','Rust','ARK','Custom server']){
      await page.locator('.wGames').getByText(name,{exact:true}).click()
      assert((await guide.locator('li').count())>=3,name)
      assert(!(await guide.textContent()).includes('skip Steam’s Play button'),name)
    }
    assert.deepEqual(errors,[])
    console.log('PASS five Steam server guides, client-only and mixed folders, client rejection and correction, six other guides and Custom')
  }finally{await browser.close()}
}
test().catch(error=>{console.error(error);process.exitCode=1})
