'use strict';
// Earliest deferred script. Only local package names and durations cross the bridge.
(()=>{
  const clock=()=>performance.now()
  const started=clock(),times=new Map(),pending=new Map()
  const label=src=>{
    try{
      const url=new URL(src,location.href),file=url.pathname.split('/').pop()
      if(url.origin===location.origin&&/^[a-z-]{1,48}\.js$/.test(file)&&
         Array.from(document.scripts).some(s=>s.src===url.href))return file
    }catch{}
    return 'desktop'
  }
  const send=(level,area,description,durationMs=0)=>{
    try{
      if(window.eccLan)window.eccLan.diagnostic(level,area,description,durationMs)
      else if(window.eccProfileStore)window.chrome.webview.postMessage({type:'desktop.diagnostic',level,area,description,durationMs})
      else console.debug('[ECC]',level,area,description,durationMs)
    }catch{}
  }
  globalThis.eccScriptTrace=(stage,name)=>{
    if(stage==='start'){pending.set(name,clock());return}
    if(!pending.has(name))return
    times.set(name,clock()-pending.get(name));pending.delete(name)
  }
  addEventListener('error',event=>{
    const source=event.filename||event.target?.src
    if(!source)return
    const file=label(source)
    if(file==='desktop')return
    const began=pending.get(file)
    send('ERROR',file,'An interface script failed. Check the installed desktop package and the related action.')
    if(began!==undefined){
      send('PERF',file,'Time before script initialization failed',clock()-began)
      pending.delete(file)
    }
  },true)
  addEventListener('DOMContentLoaded',()=>{
    for(const name of pending.keys())send('ERROR',name,'Script initialization did not finish. Check the desktop package.')
    const batch=[]
    for(const [name,ms] of times)batch.push(name+' '+ms.toFixed(2))
    // Batch once per page. Avoid a native round trip per script or per frame.
    for(let i=0;i<batch.length;i+=10){
      const entries=batch.slice(i,i+10)
      send('DEBUG','Interface startup','Measured script execution separately from file loading.')
      send('CONTEXT','Interface startup','Finished initializing '+entries.length+' desktop scripts. The next timing lists each file in milliseconds.')
      send('PERF','Interface startup',entries.join(', '),entries.reduce((sum,v)=>sum+Number(v.split(' ')[1]),0))
    }
    pending.clear();times.clear()
  },{once:true})
  times.set('diagnostics.js',clock()-started)
})()
