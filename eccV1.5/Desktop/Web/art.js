'use strict'
;globalThis.eccScriptTrace?.('start','art.js');

// Original static scenes. Seed each profile separately and reuse the completed
// illustration on return, without scheduling any work on the animation clock.
const {gameBadge, gameArt} = (() => {
  const palettes = {
    custom: ['Afterglow','050d2b','4431a3','2374df','9bf9ff','2551a1','142e66','07173b','34eaff'],
    pz: ['The last diner','15142f','73324b','ff8056','ffcf79','803c49','40223c','19162f','ff5863'],
    vh: ['Northern passage','080e32','16517a','28b6ae','fff3b1','277e91','154960','0a1d37','84ffe0'],
    hy: ['The crystalline citadel','180d54','4935af','ba68f4','ffcd98','794ac9','342775','120e43','7cf5ff'],
    pw: ['Sky islands','104084','0c99d0','90ecff','fff3b9','4ba6b3','106977','113258','ffe85a'],
    sf: ['Foundry on the rim','241344','793b80','ef8059','ffdf94','964764','532b51','211c38','ffb13b'],
    dz: ['Blood moon harvest','180c21','600c31','d61d39','ff9c4c','9c1837','580f2c','220e21','ff534a'],
    spt:['Extraction at dawn','091633','2d4263','8194a0','ffb47e','686375','34425b','121e32','ffac64']
  }
  const cache=new Map()
  const repeat=(n,fn)=>Array.from({length:n},(_,i)=>fn(i)).join('')
  const rect=(x,y,w,h,c,a=1)=>'<rect x="'+x+'" y="'+y+'" width="'+w+'" height="'+h+'" fill="'+c+'" opacity="'+a+'"/>'
  const path=(d,c,a=1)=>'<path d="'+d+'" fill="'+c+'" opacity="'+a+'"/>'
  const circle=(x,y,r,c,a=1)=>'<circle cx="'+x+'" cy="'+y+'" r="'+r+'" fill="'+c+'" opacity="'+a+'"/>'
  const line=(d,c,w=1,a=1)=>'<path d="'+d+'" fill="none" stroke="'+c+'" stroke-width="'+w+'" opacity="'+a+'"/>'
  const group=(x,y,s,body,angle=0)=>'<g transform="translate('+x+' '+y+') rotate('+angle+') scale('+s+')">'+body+'</g>'

  function gameBadge(id){
    const glyphs={
      custom:'<path d="M7 8h26v10H7zM7 22h26v10H7z" fill="#081837" stroke="#54e5ff" stroke-width="2"/><path d="M11 13h5m-5 14h5" stroke="#bc83ff" stroke-width="3"/>',
      pz:'<path d="M16 9h7v12h-7zM10 15h19v6H10zM6 29l19-6 2 4-20 6z" fill="#fff4e2"/>',
      vh:'<path d="M3 7l12 3 5 15 5-15L37 7 20 36Z" fill="#ffce71"/><path d="M8 5l12 11L32 5 20 12Z" fill="#fff2bd"/>',
      hy:'<path d="M6 5l9 3-1 9h12l-1-9 9-3-3 30-6-5 1-8H14l1 8-6 5Z" fill="#ffda80"/><path fill="#44f8ff" d="M20 10l4 6-4 6-4-6z"/>',
      pw:'<circle cx="20" cy="20" r="14" fill="#33d3fa"/><path d="M6 20h28a14 14 0 01-28 0" fill="white"/><path d="M5 20h30" stroke="#16264c" stroke-width="5"/><circle cx="20" cy="20" r="6" stroke="#152453" stroke-width="3" fill="#ffe324"/>',
      sf:'<path fill="#ffa529" d="M3 34V17l10 6V13l10 6V6h8l4 28z"/><path d="M8 26h5v4H8zm8 0h5v4h-5zm8 0h5v4h-5z" fill="#241934"/>',
      dz:'<circle cx="20" cy="20" r="16" fill="#bc122b"/><path d="M9 10h21l-10 23h-6l8-18H9z" fill="#ffeae4"/><path d="M5 28l30-14" stroke="#ff7748" stroke-width="2"/>',
      spt:'<path fill="#c8d8cd" d="M4 24l3-10 7-6h13l5 6 4 10-8 7H12z"/><path d="M6 20h28l-5 8h-6l-3-4-3 4h-6z" fill="#122033"/><path d="M11 22h5m8 0h5" stroke="#ffae30" stroke-width="2"/>'
    }
    if(!glyphs[id])return ''
    return '<svg xmlns="http://www.w3.org/2000/svg" class="block" viewBox="0 0 40 40" aria-hidden="true"><rect x=".6" y=".6" width="38.8" height="38.8" rx="8" fill="#'+palettes[id][6]+'" stroke="#'+palettes[id][7]+'"/>'+glyphs[id]+'</svg>'
  }

  function gameArt(id){
    const known=Object.hasOwn(palettes,id)
    const stage=known?(gameArt.sample==='fallback'?'next':'initial'):'fallback'
    if(gameArt.sample!=='next' && stage!==gameArt.sample && typeof globalThis.eccDiagnostic==='function'){
      gameArt.sample=stage
      const started=performance.now()
      const cached=cache.has(id)
      const elapsed=performance.now()-started
      try{
        eccDiagnostic('DEBUG','Wallpaper',cached?'Checked a cached scene.':'Checked a scene without cached artwork.')
        eccDiagnostic('CONTEXT','Wallpaper',known?'The game palette is available.':'No matching palette. Skipping generated artwork for this desktop.')
        if(!known)eccDiagnostic('ERROR','Wallpaper','Unknown wallpaper palette. Choose a supported desktop background in Appearance.')
        eccDiagnostic('PERF','Wallpaper','Scene cache lookup time.',elapsed)
      }catch{}
    }
    if(!known)return ''
    if(cache.has(id))return cache.get(id)
    const [title,...colors]=palettes[id]
    const [night,dusk,haze,light,far,mid,ink,accent]=colors.map(v=>'#'+v)
    let seed=Number.parseInt(colors[1],16)
    function rand(max){seed=(Math.imul(seed,1664525)+1013904223)>>>0;return Math.floor(max*seed/4294967296)}
    const gradient=(name,...stops)=>'<linearGradient id="'+name+'" x2="0" y2="1">'+stops.map((c,i)=>'<stop offset="'+i/(stops.length-1)+'" stop-color="'+c+'"/>').join('')+'</linearGradient>'
    const glow=(x,y,r,a=1)=>circle(x,y,r,'url(#halo)',a)
    const lamp=(x,y,r=4)=>glow(x,y,r*7,.8)+circle(x,y,r,accent)+circle(x,y,r*.58,'#fffccd')
    const water=['vh','hy','pw'].includes(id)
    const sunX={pz:465,vh:782,hy:503,pw:772,sf:422,dz:575,spt:608,custom:685}[id]
    const sunY={pz:270,vh:180,hy:219,pw:163,sf:216,dz:226,spt:325,custom:210}[id]
    const radius={pz:62,vh:44,hy:84,pw:54,sf:90,dz:106,spt:65,custom:75}[id]
    const ground=399
    let out='<svg xmlns="http://www.w3.org/2000/svg" width="100%" height="100%" viewBox="0 0 1400 600" preserveAspectRatio="none" aria-hidden="true"><title>'+title+'</title><defs>'+
      gradient('firmament',night,dusk,haze,light)+gradient('surface',haze,mid,ink,night)+gradient('glass',mid,night)+
      gradient('disc','#fffedd',light,haze)+gradient('stone',far,mid,ink)+
      '<radialGradient id="halo"><stop stop-color="'+light+'"/><stop offset=".27" stop-color="'+accent+'" stop-opacity=".6"/><stop offset="1" stop-color="'+accent+'" stop-opacity="0"/></radialGradient>'+
      '<radialGradient id="shade" r=".68"><stop offset=".48" stop-color="'+night+'" stop-opacity="0"/><stop offset="1" stop-color="#01061b" stop-opacity=".63"/></radialGradient></defs>'
    out+=rect(0,0,1400,420,'url(#firmament)')
    if(id!=='pw')out+=repeat(210,()=>circle(rand(1400),rand(260),[.6,.9,1.4][rand(3)],'#fffde2',.2+rand(70)/100))
    if(id==='vh'){
      out+=repeat(205,i=>{
        const x=180+i*5,y=116+Math.round(52*Math.sin(i/20)+22*Math.sin(i/11))
        return line('M'+x+' '+y+'l'+(i-110)+' -'+(88+rand(56)),accent,6,.12+rand(14)/100)+circle(x,y,25,accent,.024)
      })
    }
    out+=glow(sunX,sunY,320,.82)+circle(sunX,sunY,radius,'url(#disc)')
    if(id==='sf'){
      out+=group(sunX,sunY,1,repeat(9,i=>line('M-161 0a161 28 0 0 0 322 0',light,i%2?2:1,.6)), -18)
    }
    if(id==='hy'||id==='vh')out+=circle(sunX-19,sunY-13,radius*.89,dusk,.91)
    out+=repeat(45,()=>{
      const x=rand(1400),y=85+rand(235),w=25+rand(161),h=1+rand(10)
      return group(x,y,1,path('M0 0l'+w+' -'+h+' 24 '+h+' -62 3Z',rand(3)?light:night,.1+rand(18)/100))
    })
    // Faceted mountain ranges and snow ridges.
    for(let layer=0;layer<3;layer++){
      const color=[far,mid,ink][layer]
      out+=repeat(13,i=>{
        const x=i*125-80+rand(65),y=(water?125:230)+layer*60+rand(85)-Math.min(64,Math.floor(Math.abs(650-x)/9))
        const h=420-y
        return group(x,y,1,path('M-216 '+h+'L-76 57 -58 56 0 0 56 30 65 57 192 '+h+'Z',color)+
          path('M0 0l-16 62 33 12-17 40 68 35 31 '+(h-149)+'h93L65 57 56 30Z',night,.28)+
          (water&&layer===0?path('M-76 57l18-1 58-56 56 30 9 27-45-27 6 19-31-27-30 38 3-20Z','#c8ffff',.67):''))
      })
    }
    function pine(x,y,s,c){
      return group(x,y,s,path('M-3 0v-19h-23l17-26h-10l14-24h-9L0-102l14 33H5l14 24H9l17 26H3V0Z',c)+path('M0-97v75h20L6-43h10L3-68h8Z',night,.23))
    }
    out+=repeat(95,()=>pine(rand(1400),408,rand(48)/100+.2,ink))
    out+=rect(0,ground,1400,210,'url(#surface)')
    if(water){
      out+=repeat(500,()=>{
        const x=rand(1400),y=401+rand(199),w=4+rand(42)
        return rect(x,y,w,1+rand(2),Math.abs(x-sunX)<45+rand(95)?light:rand(2)?haze:ink,.1+rand(55)/100)
      })
    } else {
      out+=path('M534 399L96 600H1120L583 399Z',ink,.78)
      out+=repeat(160,()=>rect(rand(1400),401+rand(198),rand(80)+3,rand(2)+1,light,.03+rand(17)/100))
      out+=repeat(8,i=>group(553-i*i*2,401+i*i*3.7,0.15+i*.2,path('M0 0h4l-9 13h-7Z',light,.66)))
    }
    function house(x,y,s,steep=false){
      return group(x,y,s,rect(0,-110,170,110,'url(#glass)')+rect(170,-110,68,110,ink)+
        path('M-13-102L82 '+(steep?-220:-172)+' 184-102Z',mid)+path('M82 '+(steep?-220:-172)+'H157L251-102H184Z',ink)+
        line('M-13-102L82 '+(steep?-220:-172)+' 184-102',light,5,.8)+
        repeat(3,i=>group(19+i*50,-83,1,rect(0,0,27,42,ink)+rect(3,3,21,34,light)+rect(12,2,3,40,mid)+rect(1,16,25,3,mid)+glow(14,21,41,.33)))+
        repeat(8,i=>rect(178,-96+i*12,52,2,mid,.4)))
    }
    function tower(x,y,s){
      return group(x,y,s,rect(-29,-150,58,150,'url(#stone)')+rect(6,-145,23,145,night,.5)+
        path('M-41-144L0-261 41-144Z',ink)+path('M-41-144L0-261 -10-144Z',far)+
        line('M0-255v-47',accent,2)+path('M1-298l47 8-47 7Z',accent)+
        repeat(6,i=>rect(i%2?-16:2,-125+29*Math.floor(i/2),6,17,light))+lamp(0,-260,3))
    }
    function factory(x,y,scale){
      return group(x,y,scale,rect(0,-124,196,124,'url(#glass)')+rect(178,-124,30,124,ink)+rect(-6,-127,218,8,mid)+
        repeat(11,i=>group(i*16+6,-99,1,rect(0,0,10,34,i%4?light:far,.76)+rect(0,39,10,9,far)+rect(0,59,10,12,i%3?mid:accent)))+
        repeat(4,i=>rect(12+i*49,-148,21,21,ink))+line('M-4-123H206',accent,3)+lamp(9,-128,3))
    }
    function walker(x,y,s){
      return group(x,y,s,circle(0,-52,5,night)+path('M-6-47l11 1 5 12 13 2-1 4-17-2-4 12 9 16-5 2-10-15-8 16h-5l9-26Z',night))
    }
    function pole(x,y,s){
      return group(x,y,s,rect(-4,-200,8,200,ink)+rect(-33,-181,66,5,ink)+
        repeat(3,i=>line('M'+(i*28-28)+' -188q135 76 289 10',ink,2))+rect(-7,-205,12,18,ink))
    }
    if(id==='pz'){
      // Kentucky roadside. A failing neon vacancy sign over an empty highway.
      out+=house(737,414,1.24)+factory(945,405,.65)
      out+=rect(693,341,316,63,'url(#glass)')+repeat(10,i=>rect(699+i*31,345,24,48,i%4?light:haze,.88))
      out+=rect(682,312,339,34,ink)+repeat(3,i=>rect(686,316+i*10,330,3,accent))
      out+=rect(702,334,297,7,light)+glow(832,345,164,.25)
      out+=rect(660,241,10,188,night)+rect(594,222,147,60,ink)
      out+=line('M599 227H736V277H599Z',accent,4)+glow(667,251,115,.4)+
        '<text x="667" y="263" text-anchor="middle" font-family="Consolas,monospace" font-size="36" letter-spacing="3" fill="#ffebbb">DINER</text>'
      out+=pole(181,430,1.25)+pole(422,408,.62)+pole(503,408,.33)
      out+=repeat(12,i=>walker(326+rand(498),421+rand(56),.24+rand(44)/100))
      out+=walker(408,534,1.65)+walker(811,494,1.12)
    }
    if(id==='vh'){
      out+=house(872,402,.77,true)+house(785,402,.46,true)
      out+=group(600,470,1.2,
        line('M-137-70L0-259 150-43M-60-222L169-61',ink,2)+rect(-4,-266,8,268,ink)+
        path('M0-267l62 11-62 5Z',accent)+line('M-94-211L105-235',ink,8)+
        repeat(10,i=>group(-86+i*18,-211-i*2.2,1,path('M0 0h19q-24 59 0 134H0Q-24 59 0 0',i%2?'#b6393d':'#ffe8bd')))+
        path('M-176-131l46 23-12 13 27 35q99 27 238-1l38-40-11-21 31-8-11 11 4 24-43 74Q0 19-127-22l-34-74Z',ink)+
        line('M-151-93l35 42Q0-18 125-52l30-28',light,4)+
        repeat(9,i=>group(i*26-102,-29-i*i*.1,1,circle(0,0,12,light)+circle(0,0,10,i%2?mid:'#89352f')+circle(0,0,3,light)))+
        lamp(-161,-113,2)+lamp(166,-117,2))
      out+=repeat(36,()=>rect(412+rand(345),470+rand(18),14+rand(32),2,'#94fff6',.7))
    }
    if(id==='hy'){
      out+=path('M297 422L407 393 525 389 603 304 779 298 871 379 1038 417Z','url(#stone)')
      out+=tower(649,334,.7)+tower(780,344,.83)+tower(705,335,1)+house(624,340,.63,true)
      out+=tower(596,369,.53)+tower(810,363,.56)+tower(755,349,.53)
      out+=line('M319 388q133-29 293-13M835 378q144 4 239 30',mid,14)
      out+=repeat(6,i=>group(342+43*i,382-i,1,path('M-8 0h16l5 20h-26Z',ink)))
      out+=repeat(16,i=>group(287+rand(670),409+rand(32),.24+rand(59)/100,
        glow(0,-29,54,.58)+path('M0-85l16 34-9 51H-9l-9-51Z',accent)+path('M0-85v85h7l9-51Z','#3587d5')+path('M0-85l-18 34L0-59Z','white'),rand(52)-26))
      out+=repeat(25,()=>lamp(465+rand(423),294+rand(119),1.5))
    }
    if(id==='pw'){
      const island=(x,y,s)=>group(x,y,s,
        path('M-100 0l20 42 30 9 19 53 11-16 22 46 22-86 18 22 49-69Z','url(#stone)')+
        path('M-93 0l24 40 26-17 18 56 24 33 7-87 14 11 27-24Z',far)+
        repeat(13,i=>pine(-84+14*i,2,.16+rand(58)/100,mid))+
        path('M-102 3Q-45-27 91 1l-29 19-59-5-16 15-10-11-54 3Z','#539d46')+
        line('M-93 0Q-7-15 83 1','#ebff79',6)+
        repeat(6,i=>rect(23+i*3,0,3,115+rand(121),'#dbfdff',.85-.1*i)))
      out+=island(349,238,.75)+island(880,204,1.22)+island(708,306,.54)+island(641,126,.33)
      // A distant flock of gliding creatures over the water.
      const wings=path('M-91-29Q-51-43-12-8L0-13 19-7Q54-47 107-39L69-26 87-27 49-10 56-9 20 3 8 17 22 37-14 22-28 26-12 6-70-7-54-12Z',ink)+
        path('M-88-29q47-9 75 22L-49-22ZM25-9q39-31 73-29L51-24Z',accent)
      out+=group(516,230,1.19,wings,-12)+group(649,191,.4,wings,13)+group(602,176,.29,wings,18)
      out+=repeat(36,()=>circle(rand(1400),147+rand(227),2+rand(9),'#fff',.22))
    }
    if(id==='sf'){
      out+=factory(507,409,.72)+factory(855,426,1.14)
      out+=repeat(3,i=>group(667+67*i,417,1,
        rect(-24,-252+i*20,48,252,'url(#stone)')+rect(-18,-251+i*20,7,247,haze,.6)+
        repeat(4,j=>rect(-28,-241+i*20+j*22,56,6,ink))+lamp(-22,-254+i*20,3)+
        repeat(12,j=>circle(j*8,-265+i*20-j*9,12+j*2,light,.11))))
      out+=factory(598,429,1.14)
      out+=repeat(2,i=>group(230,267+i*202,1,
        rect(0,-5,607,42,ink)+rect(0,-6,607,5,accent)+
        repeat(20,j=>path('M'+(j*30)+' 2l12 28h-23Z',mid)+rect(j*30,-19,22,13,ink))+
        repeat(4,j=>rect(j*150,36,16,218,ink)),i?-12:9))
      out+=line('M854 425V259H992V136H922',ink,20)+line('M850 425V255H988V132H922',accent,5)
      out+=repeat(12,i=>lamp(572+42*i,414+rand(15),2))
    }
    if(id==='dz'){
      out+=house(703,442,1.19,true)+path('M735 442V329H872V442Z',ink)+line('M742 338l123 95M742 433l123-95',far,7)
      out+=group(409,444,1,line('M-35 0L0-229 35 0M-29-50L18-118H-17L29-50Z',ink,7)+
        repeat(10,i=>group(0,-223,1,path('M-4-5L-15-96 12-96 0 0Z',ink),i*36+6))+circle(0,-223,14,night))
      out+=repeat(30,()=>walker(256+rand(734),433+rand(52),.18+rand(71)/100))
      out+=group(486,580,1,path('M-50 30L-38-90-73-136-69-163-54-157-47-134-25-122-58-214-47-223-35-215-18-170-23-244-8-247 1-172 12-237 27-231 17-154 44-208 55-199 35-123 19-94 6 30Z',night),-21)
      out+=repeat(22,i=>group(677+i*21,521+i*3,1,rect(0,-75-rand(15),12,112,ink),rand(18)-9))+line('M665 473l457 68',ink,12)
    }
    if(id==='spt'){
      out+=path('M895 188L285 381H590Z','#ffefb3',.27)+line('M895 188L375 381','#ffeab3',1.5,.6)
      out+=factory(318,413,.89)+factory(821,425,1.08)
      out+=group(893,425,1,rect(-21,-234,42,227,ink)+rect(-48,-272,96,48,mid)+rect(-53,-285,106,15,ink)+
        repeat(6,i=>rect(-44+i*15,-264,11,28,i<3?light:night))+rect(10,-342,4,60,ink)+lamp(12,-341,3)+lamp(-41,-249,6))
      out+=group(565,415,1,line('M-40 0L0-278 40 0M-20-139L20-139M-27-83L27-83M-34-35L34-35',ink,5)+
        repeat(4,i=>line('M-'+(21+i*5)+' -'+(136-i*34)+'l'+(47+i*10)+' 34',ink,3))+lamp(0,-278,3))
      out+=group(624,479,1,path('M-126-13v-81H44l11-36H122l30 72 53 21v28Z',ink)+
        rect(-117,-88,147,51,mid)+rect(61,-120,55,49,'url(#glass)')+
        repeat(4,i=>circle(-95+80*i,-8,27,night)+circle(-95+80*i,-8,15,mid)+circle(-95+80*i,-8,9,ink))+lamp(191,-25,6)+lamp(-116,-23,3))
      out+=pole(245,444,1.38)+pole(1030,421,.93)
      out+=repeat(234,()=>circle(rand(1400),rand(600),.5+rand(3),'#efffff',.12+rand(51)/100))
    }
    for(const right of [false,true]){
      out+=group(right?1400:0,0,1,'<g transform="scale('+(right?-1:1)+' 1)">'+
        path('M0 365L103 411 184 494 254 511 365 591 455 600H0Z',ink)+
        repeat(18,i=>pine(i*15,450+i*6,1.25+rand(180)/100-i*.062,night))+'</g>')
    }
    out+=rect(0,0,1400,600,'url(#shade)')+'</svg>'
    cache.set(id,out)
    return out
  }
  return {gameArt,gameBadge}
})()

;globalThis.eccScriptTrace?.('finish','art.js');
