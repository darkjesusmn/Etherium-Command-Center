const fs=require('fs'),path=require('path'),os=require('os'),{spawn}=require('child_process'),{pathToFileURL}=require('url')
const wait=ms=>new Promise(r=>setTimeout(r,ms)),tmp=fs.mkdtempSync(path.join(os.tmpdir(),'ecc5b-'))
const chrome=process.env.ECC_TEST_CHROME||path.join(process.env.ProgramFiles,'Google','Chrome','Application','chrome.exe')
const child=spawn(chrome,['--headless=new','--disable-background-networking','--no-first-run','--disable-sync','--no-default-browser-check','--remote-debugging-port=0','--user-data-dir='+tmp,'about:blank'],{windowsHide:true,stdio:'ignore'})
async function main(){
const info=path.join(tmp,'DevToolsActivePort')
for(let i=0;i<100&&!fs.existsSync(info);i++)await wait(100)
const port=fs.readFileSync(info,'utf8').split('\n')[0]
const target=(await (await fetch('http://127.0.0.1:'+port+'/json/list')).json()).find(t=>t.type==='page')
const ws=new WebSocket(target.webSocketDebuggerUrl)
await new Promise(r=>ws.onopen=r)
let id=0,pending={},errors=[]
ws.onmessage=e=>{let m=JSON.parse(e.data);if(m.method==='Runtime.exceptionThrown')errors.push(m.params.exceptionDetails.exception?.description);if(m.id)pending[m.id](m)}
const call=(method,params={})=>new Promise(r=>{pending[++id]=r;ws.send(JSON.stringify({id,method,params}))}).then(m=>{if(m.error)throw Error(m.error.message);return m.result})
const js=async expression=>{let m=await call('Runtime.evaluate',{expression,returnByValue:true,awaitPromise:true});if(m.exceptionDetails)throw Error(m.exceptionDetails.exception.description);return m.result.value}
const size=(width,height)=>call('Emulation.setDeviceMetricsOverride',{width,height,mobile:false,deviceScaleFactor:1})
await call('Runtime.enable');await call('Network.enable');await call('Network.setBlockedURLs',{urls:['http://*','https://*']})
await size(1100,800)
const check=async expr=>{if(!await js(expr))throw Error(expr)}
const web=file=>fs.readFileSync(path.join(__dirname,'Web',file),'utf8')
await js(`const nativeProfiles=true,serverLocked=()=>false
${web('icons.js')}
${web('mod-view.js')}
${web('tools.js')}
const style=document.createElement('style')
style.textContent=${JSON.stringify(web('tools.css'))}
document.head.append(style)
const b=document.createElement('div')
b.className='content'
b.style.cssText='width:720px;height:520px;overflow:auto'
document.body.append(b)
const mods=Array.from({length:500},(_,i)=>({id:'mod'+i,name:'Item '+i,installed:true,enabled:false,versions:['42'],workshopId:String(1000+Math.floor(i/2))}))
const data={pz:{mods,configHash:'fixture',configPath:'fixture.ini',complete:true}}
const state={inspected:1,data}
const p={id:'pz',profile:'test',prefix:'pz',setup:{revision:1},tools:{'Mods & Workshop':state}}
const button=t=>Array.from(b.querySelectorAll('button')).find(x=>x.textContent===t)
const pages=[]
const batches=[]
window.toolRequest=async(tool,profile,params)=>{
  if(params.op==='Metadata'){
    batches.push(params.workshopIds)
    if(params.workshopIds.includes('1249'))throw Error('Synthetic offline')
    return {result:{items:params.workshopIds.map(workshopId=>({workshopId,name:'Package '+workshopId,
      tags:[workshopId==='1000'?'Vehicles':'Maps'],description:'Fixture summary',bytes:'1048576',
      artwork:'data:image/gif;base64,R0lGODlhAQABAIAAAAUEBAAAACwAAAAAAQABAAACAkQBADs=#'}))}}
  }
  if(params.op==='Search'){
    pages.push(params.page)
    return {result:{market:{page:params.page,more:params.page<3,total:60,items:Array.from({length:20},(_,i)=>({name:'Listing '+(params.page*20+i),workshopId:String(params.page*20+i),tags:['Build 42']}))}}}
  }
  if(params.op==='Details')return {result:{item:{workshopId:params.workshopId,name:'Synthetic preview',tags:['Build 42'],description:'Synthetic description'}}}
  window.bulk=params
  return {result:data}
}
renderGameTool(b,'Mods & Workshop',p,()=>{})
button('Bulk tools').click()
void 0`)
// Debounce and virtualized layout both run before the first metadata call.
// Wait for its result under load, then allow one more debounce for duplicates.
for(let i=0;i<60&&!await js("b.textContent.includes('Package 1000')");i++)await wait(50)
await wait(180)
await check("b.textContent.includes('Item 0')&&b.querySelectorAll('.gt-pz-item').length<30")
await check("batches.length===1&&batches[0].length>1&&batches[0].length<=32&&new Set(batches[0]).size===batches[0].length")
await check("b.textContent.includes('Package 1000')&&b.textContent.includes('1.0 MiB')&&b.querySelector('.gt-pz-installed-preview img')!==null")
await js("const category=b.querySelector('select[aria-label=\"Mod category\"]');category.value='Vehicles';category.onchange()")
await wait(250)
await check("b.querySelectorAll('.gt-pz-item').length===2&&batches.length===1")
await js("category.value='All categories';category.onchange()")
await wait(250)
await check("batches.filter(ids=>ids.includes('1000')).length===1")
await js("button('Select filtered').click();b.scrollTop=b.scrollHeight")
await wait(500)
await check("b.textContent.includes('Item 499')&&button('Enable 500')&&!button('Next')&&!button('Previous')")
await check("b.textContent.includes('Steam previews unavailable')&&batches.some(ids=>ids.includes('1249'))")
await js("button('Enable 500').click();button('Enable 500').click()")
await wait(200)
await check("bulk.selection.length===500&&bulk.op==='Enable'&&bulk.configHash==='fixture'")
await js("const field=b.querySelector('input[type=search]');field.value='mod483';field.oninput()")
await wait(200)
await check("b.querySelectorAll('.gt-pz-item').length===1&&b.textContent.includes('Item 483')")
await js("button('Discover').click()")
await wait(300)
for(let i=0;i<3;i++){await js('b.scrollTop=b.scrollHeight');await wait(350)}
await check("pages.join(',')==='1,2,3'&&b.textContent.includes('Listing 79')&&!button('Next')")
await js("button('View details').click()")
await wait(150)
await check("b.textContent.includes('Synthetic description')")
await js("button('Back').click()")
await wait(150)
await check("pages.length===3&&b.textContent.includes('Listing 79')")
if(errors.length)throw Error(errors.join())
console.log('PASS Chromium 500 virtual mods, batched thumbnails, cache, category, offline fallback, bulk payload, filter, 3 Workshop pages, details and back')
await call('Browser.close').catch(()=>{});ws.close()
}
main().catch(e=>{console.error(e);child.kill();process.exitCode=1}).finally(async()=>{
  if(child.exitCode===null)await Promise.race([new Promise(resolve=>child.once('exit',resolve)),wait(2000)])
  if(child.exitCode!==null)fs.rmSync(tmp,{recursive:true,force:true,maxRetries:4,retryDelay:100})
})
