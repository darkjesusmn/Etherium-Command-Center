const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict')
const source=fs.readFileSync(__dirname+'/Web/desktop.js','utf8')
function section(start,end){
  const i=source.indexOf(start),j=source.indexOf(end,i+1)
  assert.ok(i>=0&&j>i,start)
  return source.slice(i,j)
}
class Element{
  children=[]
  dataset={}
  attributes=new Map()
  hasAttribute(name){return name==='data-journal-request'?'journalRequest' in this.dataset:this.attributes.has(name)}
  setAttribute(name,value){this.attributes.set(name,value)}
  removeAttribute(name){if(name==='data-journal-request')delete this.dataset.journalRequest;this.attributes.delete(name)}
  classList={contains:name=>name===this.className}
  append(...items){for(const item of items){item.remove();this.children.push(item);item.parentElement=this}}
  remove(){if(this.parentElement){const list=this.parentElement.children;list.splice(list.indexOf(this),1);this.parentElement=null}}
  replaceChildren(...items){for(const item of [...this.children])item.remove();this.append(...items)}
  get childElementCount(){return this.children.length}
  get firstChild(){return this.children[0]}
  get lastElementChild(){return this.children.at(-1)}
  addEventListener(name,fn){this[name]=fn}
}
function session(prefix){
  const frames=[],logs=[],profiles=[],feed=new Element(),clear={}
  const ui={feed,logs,profiles,nativeProfiles:true,channel:'Program',gameTemplates:[{id:'mc',name:'Minecraft'}],
    window:{initializePreviewEditor(){}},document:{createElement:()=>new Element(),createTextNode:()=>new Element()},
    updateDisplayText(node,text){node.text=text},requestAnimationFrame:fn=>frames.push(fn),performance:{now:()=>0},
    destinations:new Map(),serverDestination:p=>[p.name,{p}],addProfileNav(){},button(){},Option:class{},
    sourcePicker:{add(){}},sendMode:{},message:{},drafts:new Map(),draftKey:t=>t.p.prefix,updateChat(){},
    ResizeObserver:class{observe(){}},clearTimeout,innerHeight:768,filterLogs(){},$:id=>id==='#clear'?clear:new Element()}
  ui.document.body=new Element()
  Object.assign(ui,{filteredDiscord:()=>false,hiddenDiscordIds:new Set(),discordState:null,
    revealSelection:{observe(tab){assert(tab.classList.has('selected'))}},
    logTabs:new Map(['Program','All','Minecraft ['+prefix+']','Minecraft [B]'].map(k=>{
      const classList=new Set(k==='Program'?['selected']:[])
      classList.remove=classList.delete
      return [k,{classList}]
    }))})
  vm.runInNewContext(section('const parkedLogs=', 'const logTabs=')+section("$('#clear').onclick=", 'function measurement(')+
    section('window.registerPreviewProfile=', 'function showDashboard('),ui)
  for(const key of [prefix,'B'])ui.window.registerPreviewProfile({id:'mc',prefix:key,profile:'Survival'},true)
  const view=()=>feed.firstChild.children.flatMap(group=>group.children.map(row=>row.children[3].firstChild.text))
  function drain(){while(frames.length)frames.shift()()}
  return {ui,clear,view,drain}
}
const {ui,clear,view,drain}=session('A')
ui.showLogs('Minecraft [A]')
ui.appendServerLogs([{prefix:'A',text:'a'},{prefix:'B',text:'b'}]);drain()
assert.deepEqual(view(),['a'])
ui.showLogs('Minecraft [B]')
assert.deepEqual(view(),['b'])
assert.deepEqual([...ui.logTabs].filter(([,tab])=>tab.classList.has('selected')).map(([key])=>key),['Minecraft [B]'])
ui.feed.scrollTop=-90;ui.feed.scroll()
ui.appendServerLogs([{prefix:'B',text:'b2'}]);drain()
assert.equal(ui.feed.scrollTop,-90)
ui.showLogs('Minecraft [A]')
assert.equal(ui.feed.scrollTop,0)
ui.appendServerLogs([{prefix:'A',text:'queued A'},{prefix:'B',text:'queued B'}])
clear.onclick();drain()
assert.deepEqual(view(),[])
ui.showLogs('Minecraft [B]')
assert.deepEqual(view(),['b','b2','queued B'])
ui.showLogs('All')
assert.deepEqual(view(),['b','b2','queued B'])
clear.onclick()
ui.showLogs('Minecraft [B]')
assert.deepEqual(view(),[])
// A successful prefix rename reloads the interface. Exercise the next document separately.
const renamed=session('C')
renamed.ui.showLogs('All')
renamed.ui.appendServerLogs([{prefix:'A',text:'old'},{prefix:'C',text:'new'},{prefix:'B',text:'other'}])
renamed.drain()
assert.deepEqual(renamed.view(),['new','other'])
renamed.ui.showLogs('Minecraft [C]')
assert.deepEqual(renamed.view(),['new'])
console.log('PASS synthetic same-game clear, parked and queued rows, scroll writes, post-reload prefix isolation')

