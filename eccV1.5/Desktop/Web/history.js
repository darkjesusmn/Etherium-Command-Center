'use strict'
;globalThis.eccScriptTrace?.('start','history.js')
window.eccHistoryView=function(container,profiles){
  const log=(level,message,ms)=>window.eccDiagnostic?.(level,'Performance history',message,ms)
  const dates=new Intl.DateTimeFormat(undefined,{month:'short',day:'numeric',hour:'2-digit',minute:'2-digit',hourCycle:'h23'})
  const numbers=new Intl.NumberFormat(undefined,{maximumFractionDigits:3})
  const metrics={
    cpu:['CPU usage','%'],ram:['RAM',' GiB'],players:['Players',''],uptimeSec:['Uptime',''],
    crashes:['Confirmed unexpected exits',''],cpuTemp:['CPU temperature',' °C'],gpuTemp:['GPU temperature',' °C'],
    diskGrowthGiB:['ECC drive growth',' GiB'],read:['Disk read',' MiB/s'],write:['Disk write',' MiB/s'],
    samples:['Observations',''],pairedSamples:['Paired CPU and RAM readings','']
  }
  const ranges={hour:'1 min',day:'15 min',week:'1 hour',month:'6 hour'}
  const format=(key,n)=>{
    if(!Number.isFinite(n))return '—'
    if(key==='uptimeSec')return n>=3600?Math.floor(n/3600)+'h '+Math.floor(n%3600/60)+'m':Math.floor(n/60)+'m '+n%60+'s'
    return numbers.format(n)+metrics[key][1]
  }
  const make=(parent,tag,cls,text)=>{
    const el=document.createElement(tag)
    if(cls)el.className=cls
    if(text!==undefined)el.textContent=text
    parent.append(el)
    return el
  }
  const select=(parent,name,label)=>{
    const el=make(parent,'select')
    el.dataset.history=name
    el.setAttribute('aria-label',label)
    return el
  }
  container.replaceChildren()
  const bar=make(container,'div','p12-row')
  const target=select(bar,'target','History source')
  target.add(new Option('Host',''))
  for(const p of profiles)if(p.prefix)target.add(new Option((p.profile||p.name||p.prefix)+' ['+p.prefix+']',p.prefix))
  let range='day',view=null,requesting=false,changed=false
  for(const key of Object.keys(ranges)){
    const button=make(bar,'button','',key[0].toUpperCase()+key.slice(1))
    button.type='button'
    button.dataset.range=key
    button.onclick=()=>{if(range!==key){range=key;load()}}
  }
  const intervals=make(bar,'small','push')
  const refresh=make(bar,'button','','Refresh')
  refresh.type='button'
  refresh.dataset.history='refresh'
  const status=make(container,'p','warn')
  status.dataset.history='status'
  status.setAttribute('role','status')
  const cards=make(container,'div','p12-cards')
  const split=make(container,'div','p12-split')
  const box=make(split,'div','p12-box')
  const title=make(box,'div','p12-row')
  make(title,'h3','','Resource history')
  const metric=select(title,'metric','History metric')
  metric.className='push'
  const summary=make(box,'small')
  summary.setAttribute('aria-live','polite')
  const svg=document.createElementNS('http://www.w3.org/2000/svg','svg')
  svg.setAttribute('class','p12-chart')
  svg.setAttribute('viewBox','0 0 760 200')
  svg.setAttribute('preserveAspectRatio','none')
  svg.setAttribute('role','img')
  box.append(svg)
  const axis=make(box,'div','p12-row')
  const left=make(axis,'small')
  make(axis,'small','push','Blank = missing · Amber = partial')
  const right=make(axis,'small','push')
  const table=make(box,'details')
  table.dataset.history='table'
  let labels,labelsStart,labelsStep
  const markers=make(split,'div','p12-box')
  markers.dataset.history='markers'

  function choices(){
    const previous=metric.value
    metric.replaceChildren()
    for(const [key,[label]] of Object.entries(metrics)){
      if((target.value?['cpuTemp','gpuTemp','diskGrowthGiB']:['players','crashes']).includes(key))continue
      metric.add(new Option(label,key))
    }
    if([...metric.options].some(o=>o.value===previous))metric.value=previous
  }
  function overview(){
    const rows=view.points.filter(Boolean)
    const peak=key=>format(key,Math.max(...rows.map(p=>p[key]).filter(Number.isFinite)))
    const card=(label,value)=>{
      const el=make(cards,'div','p12-box')
      make(el,'small','',label)
      make(el,'strong','',value)
    }
    cards.replaceChildren()
    card('Peak CPU',peak('cpu'))
    card('Peak RAM',peak('ram'))
    if(view.prefix){
      card('Peak players',peak('players'))
      card('Longest uptime',peak('uptimeSec'))
      card('Crashes',rows.length?rows.reduce((sum,p)=>sum+(p.crashes||0),0):'—')
    }else{
      card('Peak CPU temp',peak('cpuTemp'))
      card('Peak GPU temp',peak('gpuTemp'))
      card('Longest uptime',peak('uptimeSec'))
    }
    const complete=rows.filter(p=>p.samples>0&&!p.gap).length
    card('Coverage',Math.round(100*complete/view.points.length)+'%')
    markers.replaceChildren()
    make(markers,'h3','','Change markers')
    const marked=rows.filter(p=>p.markers?.length).reverse()
    if(!marked.length)make(markers,'p','','No recorded changes in this window.')
    for(const p of marked.slice(0,6)){
      const entry=make(markers,'div','p12-entry')
      const label=make(entry,'b','',p.markers.join(' · '))
      make(label,'small','',dates.format(p.time)+' interval')
      make(entry,'strong','',view.prefix||'Host')
    }
    if(marked.length>6)make(markers,'small','','Older markers appear in the interval table.')
    make(markers,'small','',complete+' of '+view.points.length+' intervals have continuous observations. Coverage can vary by metric.')
    make(markers,'small','',view.prefix?'Crashes count confirmed unexpected-exit recovery notices only. History includes earlier profile revisions.':
      'Uptime follows Windows. Growth measures the ECC drive within each interval.')
  }

  function graph(){
    if(!view)return
    const {points,stepMs}=view,key=metric.value,label=metrics[key][0]
    const values=points.map(p=>Number.isFinite(p?.[key])?p[key]:null)
    const present=values.filter(Number.isFinite)
    const min=Math.min(...present),max=Math.max(...present)
    const low=Math.min(0,min),high=Math.max(0,max)
    const first=points.findIndex(Boolean)
    const start=first<0?(Math.floor(Date.now()/stepMs)-points.length+1)*stepMs:points[first].time-first*stepMs
    if(labelsStart!==start||labelsStep!==stepMs||labels?.length!==points.length){
      labelsStart=start
      labelsStep=stepMs
      labels=points.map((_,i)=>dates.format(start+i*stepMs))
    }
    left.textContent=labels[0]
    right.textContent=labels.at(-1)
    summary.textContent=present.length?label+' · '+format(key,min)+' to '+format(key,max)+' · '+present.length+' of '+points.length+' intervals':
      'No '+label.toLowerCase()+' readings in this window.'
    svg.setAttribute('aria-label',summary.textContent+'. See interval readings below for exact values.')
    // Each partial bin stands alone. Never connect a segment across a missing
    // reading, even if neighbouring intervals have valid values.
    const y=n=>Math.round(190-180*(n-low)/(high-low||1))
    const zero=y(0)
    let line='',fill='',dots='',begin=null,last
    function end(){
      if(begin!==null)fill+='L'+last+' '+zero+'H'+begin+'Z'
      begin=null
    }
    values.forEach((n,i)=>{
      if(n===null){end();return}
      const x=Math.round(5+750*i/Math.max(1,points.length-1)),v=y(n)
      const partial=points[i].gap
      if(partial)end()
      else{
        const cmd=(begin===null?'M':'L')+x+' '+v
        line+=cmd
        fill+=cmd
        begin??=x
        last=x
      }
      dots+='<circle cx="'+x+'" cy="'+v+'" r="'+(partial?3.5:2)+'" fill="'+(partial?'#ffd36c':'var(--cyan)')+'"><title>'+
        labels[i]+' · '+format(key,n)+(partial?' · partial':'')+'</title></circle>'
    })
    end()
    svg.innerHTML='<defs><linearGradient id="historyFade" x2="0" y2="1"><stop stop-color="var(--cyan)" stop-opacity=".3"/><stop offset="1" stop-color="var(--cyan)" stop-opacity="0"/></linearGradient></defs>'+
      [10,55,100,145,190].map(h=>'<path stroke="var(--line)" d="M0 '+h+'H760"/>').join('')+
      (low<0?'<path stroke="currentColor" stroke-dasharray="4 4" d="M0 '+zero+'H760"><title>Zero growth</title></path>':'')+
      '<path d="'+fill+'" fill="url(#historyFade)"/><path stroke="var(--cyan)" stroke-width="2" fill="none" d="'+line+'"/>'+dots
    table.replaceChildren()
    make(table,'summary','','Interval readings and markers')
    // Keep up to 168 rows off the refresh path while the fallback table is closed.
    table.ontoggle=()=>{
      if(!table.open||table.querySelector('table'))return
      const grid=readings(points,values,key,label)
      table.append(grid)
    }
    if(table.open)table.ontoggle()
  }
  function readings(points,values,key,label){
    const grid=document.createElement('table')
    grid.setAttribute('aria-label',label+' by local interval')
    const heading=make(grid,'tr')
    for(const title of ['Local start',label,'Status','Markers'])make(heading,'th','',title).scope='col'
    for(let i=points.length-1;i>=0;i--){
      const row=make(grid,'tr'),p=points[i]
      make(row,'th','',labels[i]).scope='row'
      make(row,'td','',format(key,values[i]))
      make(row,'td','',values[i]===null?'Missing':p.gap?'Partial':'Observed')
      make(row,'td','',p?.markers?.join(' · ')||'—')
    }
    return grid
  }

  async function load(){
    if(requesting){changed=true;return}
    const prefix=target.value,requested=range,before=performance.now()
    requesting=refresh.disabled=true
    const sameScope=view?.prefix===prefix&&view.range===requested
    cards.hidden=split.hidden=!sameScope
    status.hidden=sameScope
    status.textContent='Loading history…'
    for(const b of bar.querySelectorAll('[data-range]'))b.setAttribute('aria-pressed',String(b.dataset.range===range))
    intervals.textContent=ranges[range]+' intervals · Local time'
    try{
      const data=await (window.eccLan?.performanceRead||window.planningRequest)('History',{prefix,range})
      if(!bar.isConnected||changed)return
      if(data?.prefix!==prefix||data.range!==requested||!Array.isArray(data.points)||!data.points.length||
        data.points.length>168||!Number.isFinite(data.stepMs)||data.stepMs<=0)throw new Error('Invalid history')
      view=data
      overview()
      graph()
      cards.hidden=split.hidden=false
      status.textContent=view.warning||''
      status.hidden=!view.warning
      log('DEBUG','Rendered '+requested+' history for '+(prefix?'a profile':'the host'));log('CONTEXT',view.warning?'History opened with a warning. Check the displayed intervals before relying on them.':'ECC displayed the requested performance history.')
    }catch{
      if(!bar.isConnected||changed)return
      status.hidden=false
      status.textContent=sameScope?'Refresh failed. Showing the previous readings.':'History unavailable. Select Refresh to try again.'
      log('DEBUG','History response or display failed for '+(prefix?'a profile':'the host')+' during '+requested+'.');log('CONTEXT',status.textContent);log('ERROR','Could not display verified history. Select Refresh and confirm the interval and target before relying on the readings.')
    }finally{
      requesting=refresh.disabled=false
      log('PERF','Read and render performance history',performance.now()-before)
      if(changed&&bar.isConnected){changed=false;load()}
    }
  }
  target.onchange=()=>{choices();load()}
  metric.onchange=graph
  refresh.onclick=load
  log('CONTEXT','Opened performance history.')
  choices()
  load()
}
;globalThis.eccScriptTrace?.('finish','history.js')
