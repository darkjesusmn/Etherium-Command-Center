// Disposable browser fixtures only. No ECC host or profile files.
const fs=require('node:fs'),path=require('node:path'),os=require('node:os')
const {spawnSync}=require('node:child_process')
const chrome=process.env.ECC_TEST_CHROME||process.env.CHROME||path.join(process.env.ProgramFiles,'Google','Chrome','Application','chrome.exe')
const temp=fs.mkdtempSync(path.join(os.tmpdir(),'ecc-fields-'))
const src=fs.readFileSync(path.join(__dirname,'Web','editors.js'),'utf8')
  .replace('const fieldViews=', 'window.fixture={parse,renderDocument,templates};const fieldViews=')
const css=fs.readFileSync(path.join(__dirname,'Web','editors.css'),'utf8')
function fixture(){
  const body=document.querySelector('main'),stage=document.querySelector('.edstage')
  function assert(ok,label){if(!ok)throw Error(label)}
  const {parse,renderDocument,templates}=window.fixture
  const p={name:'Fixture',id:'hy',profile:'Local',prefix:'HY',capacity:8,players:0,windows:[]}
  for(const id of ['hy','spt','dz','vh','pw','pz','sf','mc']){
    const data=window.initializePreviewEditor({...p,id})
    for(const doc of data.docs){
      const fields=parse(doc)
      for(const f of fields)assert(doc.draft.slice(f.at,f.end)===f.encode(f.value),id+' span '+f.key)
      renderDocument(stage,doc,'Generated',()=>{},()=>{},{...p,id})
      assert(stage.querySelector('.cfgIdentity'),id+' identity')
    }
  }
  const samples=[
    ['config.json','{\n "users":[{"id":9007199254740999,"enabled":true}],"scale":-1.2e+5\n}','enabled','false','true'],
    ['serverconfig.xml','<root><!-- <p name="test" value="skip"/> --><p value="A&amp;B" name="ServerName" /></root>','ServerName','C&amp;D','A&amp;B'],
    ['PalWorldSettings.ini','; comment\nOptionSettings=(ServerName="A,B", RCONEnabled=True) ; kept','RCONEnabled','False','True'],
    ['adminlist.txt','// comment\n  1234 // note\n','Player ID','5678','1234'],
    ['server.yml','world:\n  enabled: true # keep\n','enabled','false','true']
  ]
  for(const [file,draft,key,replacement,prior] of samples){
    const doc={file,draft}
    renderDocument(stage,doc,'Generated',()=>{},()=>{},p)
    const input=stage.querySelector('.cfgSettings input[aria-label="'+key+'"]')
    assert(input,file+' field')
    if(input.type==='checkbox')input.click()
    else{input.value=replacement.replace('&amp;','&');input.oninput()}
    assert(doc.draft===draft.replace(prior,replacement),file+' round trip')
    const search=stage.querySelector('input[type=search]')
    search.value='absent-setting';search.oninput()
    assert(!stage.querySelector('.cfgSettings label'),file+' search')
  }
  window.nativeProfiles=true
  window.renderEditor(body,'Profile Editor',p,()=>{},()=>{})
  const nav=body.querySelector('.ednav')
  nav.scrollTop=140
  const before=nav.scrollTop
  nav.querySelector('[data-action="page:Safety"]').click()
  assert(before>0&&body.querySelector('.ednav').scrollTop===before,'sidebar retention')
  document.body.textContent='PASS eight games, span edits, toggles, search, profile navigation'
}
try{
  const html=path.join(temp,'index.html')
  fs.writeFileSync(html,'<!doctype html><meta charset="utf-8"><style>'+css+'main{width:800px;display:flex;flex-direction:column;height:280px}</style><main class="content eccEditor"><div class="edstage"></div></main><script>window.nativeProfiles=false;\n'+src+'\ntry{('+fixture.toString()+')()}catch(e){document.body.textContent="FAIL "+e.stack}</script>')
  const result=spawnSync(chrome,['--headless','--disable-gpu','--disable-background-networking','--no-first-run','--user-data-dir='+temp,'--dump-dom',require('node:url').pathToFileURL(html).href],{encoding:'utf8',timeout:25000,windowsHide:true})
  const message=result.stdout?.match(/<body>(PASS|FAIL)[\s\S]*?<\/body>/)?.[0]
  if(!message?.startsWith('<body>PASS'))throw Error(message||result.error||result.stderr.slice(-400))
  console.log(message)
}finally{
  fs.rmSync(temp,{recursive:true,force:true,maxRetries:5})
}
