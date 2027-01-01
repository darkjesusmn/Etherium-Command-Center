;globalThis.eccScriptTrace?.('start','agents.js');
(() => {
  'use strict';
  const providers = [
    ['hermes','Hermes','AI Agents','#23eeff'],
    ['local','Local LLM','cpu','#34f2a0'],
    ['grok','Grok','net','#8eaaff'],
    ['claude','Claude','terminal','#ffb068'],
    ['codex','Codex','code','#ce81ff'],
    ['chatgpt','ChatGPT','AI Agents','#37dac2']
  ];
  const agents = providers.map(([provider,name,icon,color]) => ({
    provider,name,icon,color, local:provider==='hermes'||provider==='local',
    messages:[], draft:'', config:{}, notice:''
  }));
  let current = agents[0], root, ready = false, pending = '', settings = false;
  let mode='api';
  let lanRequest;
  const websites={chatgpt:'chatgpt.com',codex:'chatgpt.com/codex',claude:'claude.ai',grok:'grok.com'};
  const find = selector => root.querySelector(selector);
  const diagnostic = (level,label,duration=0) => window.eccDiagnostic?.(level,'AI Agents',label,duration);

  const guides={
    codex:['https://developers.openai.com/api/docs/quickstart',
      'Open platform.openai.com in your browser. Choose a project for ECC, check API billing and limits, then create a project API key under API keys. Allow model listing and Responses requests.',
      'Choose a text model your project can use with the Responses API. Copy its exact model ID from the OpenAI model catalog. A ChatGPT login or an existing Codex session cannot fill these fields.',
      'Enter the model ID and OpenAI API key. ECC sends individual prompts to /v1/responses. It does not attach to a Codex workspace or give access to files.'],
    claude:['https://platform.claude.com/docs/en/get-started',
      'Sign in to the Claude developer platform at platform.claude.com. Select the workspace for ECC, check API credits and create a key under API Keys.',
      'Open the model catalog and copy the API ID of a Claude model available to your workspace that supports Messages. Use the ID rather than the display name.',
      'Enter Model ID and API key. ECC uses the Anthropic Messages API directly. Your Claude chat login and Claude Code session stay separate.'],
    grok:['https://docs.grok.com/developers/quickstart',
      'Sign in at console.x.ai. Select your team, check API credits and create a dedicated ECC key in API Keys.',
      'Choose a text model available to your team that accepts Responses requests. Copy the API model ID from the catalog, including any version suffix.',
      'Enter Model ID and the xAI API key. ECC supplies the Grok API address. A consumer Grok login cannot authenticate these requests.'],
    local:['https://docs.ollama.com/quickstart',
      'Install Ollama on the computer that will run the model. Start Ollama. In a terminal on that computer, run ollama pull gemma4:e2b or choose a model that fits your hardware. Run ollama list to check its name.',
      'On the ECC computer, use http://127.0.0.1:11434 for API server if Ollama runs here. Enter the complete installed tag such as gemma4:e2b in Model ID. Local Ollama normally needs no key.',
      'For a different PC, use the private address of its reachable Ollama service. ECC calls /api/tags and /api/chat. Leave Web interface empty unless you run a separate chat page.'],
    hermes:['https://hermesagent.com/docs/user-guide/features/api-server',
      'Install Hermes Agent and configure its model provider. In ~/.hermes/.env set API_SERVER_ENABLED=true and set API_SERVER_KEY to a new private secret on a separate line. Start or restart the gateway with hermes gateway.',
      'For a same-PC gateway, enter http://127.0.0.1:8642 in API server, hermes-agent in Model ID and your gateway secret in API key. ECC adds /v1/models and /v1/chat/completions.',
      'For a web dashboard, switch to Website and enter its actual page URL. Save and choose Open interface. The gateway API and dashboard may have different ports. Review Hermes tool access separately. Its tools may act on the Hermes computer.']
  }
  guides.chatgpt=[...guides.codex.slice(0,3),'Use the model ID and API key here. The ChatGPT website and app are separate sessions. Only the configured API receives the summary you choose to share.']
  function setupGuide(a){
    const start=performance.now()
    diagnostic('DEBUG','Preparing the offline setup guide for '+a.name+'.')
    const dialog=document.createElement('dialog')
    try{
      dialog.className='ea-guide'
      dialog.setAttribute('aria-labelledby','ea-guide-title')
      const add=(parent,tag,text)=>{const el=document.createElement(tag);el.textContent=text;parent.append(el);return el}
      const top=add(dialog,'div','')
      top.className='ea-actions'
      add(top,'h2',a.name+' · API chat setup').id='ea-guide-title'
      add(top,'button','Close').onclick=()=>dialog.close()
      const body=add(dialog,'section','')
      const [url,...steps]=guides[a.provider]
      add(body,'p',nativeProfiles?'Use the Windows account that runs ECC.':'Browser simulation only. Use dummy data here. Open the ECC desktop app for a real connection.')
      add(body,'h3','1 · Prepare '+a.name)
      const source=add(body,'p','Official guide · ')
      add(source,'code',url)
      const copy=add(source,'button','Copy URL')
      copy.onclick=async()=>{
        try{await navigator.clipboard.writeText(url);copy.textContent='Copied'}
        catch{copy.textContent='Select the URL to copy';diagnostic('ERROR','Could not copy the public setup URL.')}
      }
      const list=add(body,'ol','')
      steps.forEach(step=>add(list,'li',step))
      if(a.local){
        add(body,'h3','Using LM Studio instead?')
        add(body,'p','In LM Studio, load a chat model. Open Developer, start the local server and copy the model identifier and port. See https://lmstudio.ai/docs/developer/openai-compat for the API format.')
        add(body,'p','In ECC use the Hermes connection for its compatible API. This shares one slot with Hermes. Saving here replaces that connection and its tool grants. Keep your existing setup if you need Hermes running alongside LM Studio.')
        add(body,'p','In Hermes → Connection, enter the model identifier and the server address, for example http://127.0.0.1:1234. ECC adds /v1 automatically. Use your LM Studio token if authentication is enabled. Otherwise clear any saved Hermes key. Save, test, then send a short message before granting any tool access.')
      }
      if(a.local)add(body,'p','Another PC must already accept requests from the ECC host. Loopback points to the ECC computer. Use a private IPv4 address and port with no API path. Keep access on your LAN, restrict it to ECC and use trusted HTTPS for keys. Never forward the service port to the internet.')
      else add(body,'p','API requests may incur charges. Keep the key in the API key field only. Never paste it into chat, Discord or a support log.')
      add(body,'h3','2 · Save and verify')
      const check=add(body,'ol','')
      add(check,'li','Open Connection, fill in the fields above and choose Save connection. A blank key retains the saved one. To replace it, enter the new key. Changing a local address requires replacing or clearing its saved key.')
      add(check,'li',lanRequest?'Use Test connection on the server PC to check model availability.':'Choose Test connection. A model list confirms that the API responds. An empty list means you still need an available model. This test does not check the selected model.')
      add(check,'li','Send “Reply with ECC ready and nothing else.” Check for a text reply. Each message is independent. For a practical test, paste a short log excerpt with private details removed and ask for a diagnosis.')
      const issue=add(body,'details','')
      add(issue,'summary','Connection failed or chat did not answer?')
      add(issue,'p','Access denied · Check the project, key and model permissions. Model missing · Check the exact model ID and API format. Timeout · Check that the service is running and reachable from ECC. Rate limit · Check usage, credits and retry later.')
      add(issue,'p','ECC protects saved keys under the current Windows account. After moving computers you may need to enter them again. To retire a key, select Remove saved key, save, then revoke it at the provider.')
      add(body,'h3','3 · What can the agent control?')
      add(body,'p','API chat, websites and installed apps have no automatic ECC permissions. On the desktop, use ECC tools to grant access to one running profile for 15 minutes. Refresh snapshot reads locally. Analyze and Review stop ask before sending summary counts and metrics to the configured API.')
      add(body,'p','Observer can inspect and analyze. Other roles can review tasks and open the existing editors for manual changes. Operator, Autonomous and Administrator can refresh a player roster. Immediate stops require explicit approval within 60 seconds. Operator and Autonomous can authorize one five-minute last-player watch. It requires an occupied roster followed by a fresh empty roster. Disable all tools or leave AI Agents to revoke access. An action already underway may still finish.')
      add(body,'p','Administrator can request a proposal to change automatic restarts, schedule a single restart in 30 minutes or send a fixed notice to a configured Discord channel. Review the exact effect in Requests and approve once within 60 seconds. Other edits stay in their original tools. Never paste passwords or keys into prompts.')
      add(body,'p','Agents cannot install or update Hytale. Stop Hytale and use its official downloader on the server PC. Verify files in Hytale Manager before starting.')
      add(body,'p','For offline Minecraft, Project Zomboid, Hytale or SPT, select Administrator and enable offline changes. Read the saved profile. Select an existing Minecraft setting or installed server mod, request a proposal and review the exact target. Only the game and action type go to the model. If the file changes, read it again before retrying.')
      add(body,'p','Discord commands have separate permissions under Discord → Commands. Discord AI replies use local Ollama on the ECC host. Selecting this provider does not change either feature.')
      if(!settings&&ready&&!pending)add(dialog,'button','Open API connection').onclick=()=>{dialog.close();mode='api';settings=true;render()}
      dialog.onclose=()=>dialog.remove()
      root.append(dialog)
      dialog.showModal()
      diagnostic('CONTEXT','Opened the setup guide for '+a.name+'. No provider request was sent.')
    }catch(error){dialog.remove();diagnostic('ERROR','Could not open the provider setup guide.');throw error}
    finally{diagnostic('PERF','Prepared provider setup guide.',performance.now()-start)}
  }
  function render() {
    const started=performance.now();
    diagnostic('DEBUG','Preparing the provider view.');
    try {
      paintProvider();
      diagnostic('CONTEXT',settings?'Opened connection settings.':'Displayed the active conversation.');
    } catch(error) {
      diagnostic('ERROR','Could not display the provider view. Check the selected connection.');
      throw error;
    } finally { diagnostic('PERF','Rendered provider view.',performance.now()-started); }
  }
  function paintProvider() {
    const a = current, c = a.config;
    const canTest = a.local ? !!c.endpoint : !!c.hasKey;
    const chatReady = lanRequest ? c.chatReady===true : !!c.model && canTest;
    const locked = !!pending || !ready;
    root.innerHTML = '<div class="ea-title">'+ico('AI Agents')+'AI Agents<small>No ECC server access</small><button class="ea-help">API setup guide</button></div>'+
      '<div class="ea-grid"><div class="ea-list"></div><div class="ea-pane">'+
      '<div class="ea-modes" role="group" aria-label="Connection method"></div>'+
      '<div class="ea-bar"><strong></strong><button class="ea-test">Test connection</button>'+
      '<button class="ea-open">Open interface</button><button class="ea-config">'+ico('settings')+
      (settings?'Back to chat':'Connection')+'</button></div>'+
      '<div class="ea-note" role="status"></div><div class="ea-content"></div></div></div>';
    find('.ea-help').onclick=()=>setupGuide(a)
    find('.ea-help').disabled=!!pending
    for(const [id,label,icon] of [['app','Installed app','Dashboard'],['web','Website','net'],['api','API chat','terminal'],...(window.eccAgentTools&&nativeProfiles?[['tools','ECC tools','settings']]:[])]){
      if(lanRequest&&id!=='api')continue
      const button=document.createElement('button')
      button.innerHTML=ico(icon)+label
      button.dataset.mode=id
      button.setAttribute('aria-pressed',String(mode===id))
      button.disabled=!!pending||settings
      button.onclick=()=>{if(mode!==id){mode=id;a.notice='';render()}}
      find('.ea-modes').append(button)
    }
    for (const item of agents) {
      if(lanRequest&&ready&&!item.config.provider)continue
      const btn = document.createElement('button');
      btn.className='ea-provider';
      btn.dataset.id=item.provider;
      btn.style.setProperty('--accent',item.color);
      btn.setAttribute('aria-pressed',String(item===a));
      btn.innerHTML=ico(item.icon)+'<span>'+item.name+'<small></small></span>';
      const status = mode==='app'?(item.config.appName?'App linked':'Choose app'):
        mode==='web'?(item.local?(item.config.webUrl?'Website saved':'Add address'):'Official site'):
        ready&&!(item.local?item.config.endpoint:item.config.hasKey)?'Not configured':item.config.status || (ready?'Not configured':'Unknown');
      btn.querySelector('small').textContent=status;
      btn.dataset.status=status;
      btn.disabled=!!pending || (settings && item===a);
      btn.onclick=()=>{
        if (a!==item) {
          current=item;
          settings=false;
          diagnostic('DEBUG','Selected another AI provider.');
          render();
        }
      };
      find('.ea-list').append(btn);
    }
    if(mode==='tools'&&ready&&!pending){window.eccAgentTools.mount(root,a);return}
    const title=find('.ea-bar strong');
    title.textContent=a.name+(mode==='api'&&c.model?' · '+c.model:'');
    title.dataset.tip=title.textContent;
    find('.ea-test').disabled=locked || !canTest;
    find('.ea-test').hidden=!!lanRequest||settings||mode!=='api';
    find('.ea-test').onclick=()=>request('Test');
    find('.ea-open').hidden=mode!=='web'||!a.local;
    find('.ea-open').disabled=locked || !c.webUrl;
    find('.ea-open').onclick=()=>request('Open');
    find('.ea-config').disabled=locked||!!lanRequest&&!c.revision;
    find('.ea-config').hidden=mode!=='api';
    find('.ea-config').onclick=()=>{settings=!settings; a.notice=''; render();};
    updateNote(a);
    if (!ready) {
      if (!pending) {
        const retry=document.createElement('button');
        retry.textContent='Retry loading connections';
        retry.onclick=()=>request('Get');
        find('.ea-content').append(retry);
      }
    } else if(mode!=='api')showLink(a,locked)
    else if (settings) showSettings(a);
    else showChat(a,chatReady);
  }

  function updateNote(a){
    const note=find('.ea-note'),message=pending||a.notice;
    note.hidden=!message;
    note.classList.toggle('ea-error',!pending&&!!a.failed);
    if(message&&a.saveFeedback&&window.eccFeedback){
      if(!note.querySelector('.ecc-feedback'))note.replaceChildren();
      window.eccFeedback(note,{...a.saveFeedback,reason:message});
    }else{
      window.eccFeedback?.(note,null);
      note.textContent=message;
    }
  }

  function showLink(a,locked){
    const box=document.createElement('div')
    box.className='ea-link'
    find('.ea-content').append(box)
    const row=(tag,value)=>{const el=document.createElement(tag);el.textContent=value;box.append(el);return el}
    const action=(label,op,data)=>{
      const b=row('button',label)
      b.disabled=locked
      b.dataset.action=op
      b.onclick=()=>request(op,data?.())
    }
    const c=a.config
    if(!nativeProfiles)row('small','Preview only · No application or website will be opened.')
    if(mode==='app'){
      row('h3',a.provider==='claude'?'Claude or Claude Code':a.name+' on this PC')
      row('p','Choose a trusted Windows application installed on the PC running ECC. Launch it in its own window and sign in there. Its conversations and permissions stay in the app.')
      row('small',(a.provider==='codex'?'If ECC detects the Windows Codex package, you can select it directly. ':'')+'For a manual link, select the installed .exe on a local drive. Shortcuts and command scripts are unsupported. If the executable changes after an update, link it again.')
      row('strong',c.appName||'No application linked')
      if(c.appName)action('Launch app','LaunchApp')
      action(c.appName?'Change app':'Choose app','PickApp')
      if(c.appName)action('Unlink app','UnlinkApp')
      row('small','Unlinking removes the shortcut from ECC. It leaves the installed app and API settings in place.')
    }else if(a.local){
      row('h3',a.name+' web interface')
      row('p','Enter the dashboard URL on this PC or a private LAN address. Include the port and page path if needed. Leave out credentials, query strings and fragments.')
      const address=row('input','')
      address.setAttribute('aria-label','Web interface URL')
      address.placeholder='http://192.168.1.20:3000'
      address.value=c.webUrl||''
      address.disabled=locked
      action('Save website','SaveWebsite',()=>({webUrl:address.value.trim()}))
      if(c.webUrl)action('Remove website','SaveWebsite',()=>({webUrl:''}))
      row('small','Open interface loads the saved page inside ECC. API chat has its own server address and model.')
      address.oninput=()=>{find('.ea-open').disabled=!c.webUrl||address.value.trim()!==c.webUrl}
    }else{
      row('h3',a.name+' on the web')
      row('strong',websites[a.provider])
      row('p','Open the official site in your default browser. Sign in on the website. ECC does not receive your browser login or require an API key to open the site.')
      action('Open website','Website')
    }
  }

  function showSettings(a) {
    const c=a.config;
    find('.ea-content').innerHTML='<form class="ea-settings" autocomplete="off">'+
      '<div class="ea-fields">'+
      (a.local?'<label>API server<input name="endpoint" placeholder="http://localhost:11434"></label>'+
        '<small>Enter the '+(a.provider==='local'?'Ollama':'OpenAI-compatible')+' API address without a path and a model ID. LAN keys require HTTPS.</small>':
        '<small>'+({chatgpt:'Use a separate OpenAI API configuration. A ChatGPT website login does not grant ECC access.',codex:'Use an OpenAI API key and a model that supports the Responses API. This chat is separate from your Codex app session.',claude:'Use your Anthropic API key and Claude model ID.',grok:'Use your xAI API key and Grok model ID.'})[a.provider]+'</small>')+
      '<label>Model ID<input name="model" maxlength="128" placeholder="Model served by your provider"></label>'+
      '<label>API key'+(a.local?' (optional)':'')+'<input name="key" type="password" autocomplete="new-password" placeholder="'+(c.hasKey?'Leave blank to retain saved key':'Enter API key')+'"></label>'+
      '<label class="ea-clear"><input type="checkbox" name="clearKey">Remove saved key</label>'+
      '<small class="ea-rekey">Changing the API address requires a new key or removal of the saved key.</small></div>'+
      '<div class="ea-actions"><button type="button">Cancel</button><button class="primary" type="submit">Save connection</button></div></form>';
    const form=find('.ea-settings'), f=form.elements;
    if(lanRequest){
      f.key.maxLength=4096;
      if(f.endpoint)f.endpoint.maxLength=128;
    }
    for (const k of ['model','endpoint','webUrl']) if (f[k]) f[k].value=c[k]||'';
    find('.ea-clear').hidden=!c.hasKey;
    find('.ea-rekey').hidden=!a.local || !c.hasKey;
    f.clearKey.onchange=()=>{f.key.disabled=f.clearKey.checked; if(f.key.disabled) f.key.value='';};
    form.querySelector('[type=button]').onclick=find('.ea-config').onclick;
    form.onsubmit=e=>{
      e.preventDefault();
      const payload={model:f.model.value.trim(),endpoint:f.endpoint?.value.trim()||'',clearKey:f.clearKey.checked};
      if(f.key.value.trim()) payload.key=f.key.value.trim();
      request('Save',payload);
    };
  }

  function showChat(a,chatReady) {
    find('.ea-content').innerHTML='<div class="ea-transcript" role="log"></div>'+
      '<form class="ea-chat"><textarea aria-label="Message" placeholder="Ask a question · Shift + Enter for a new line" rows="2" maxlength="8000"></textarea>'+
      '<button type="submit" class="primary">'+ico('send')+'Send</button></form>';
    const log=find('.ea-transcript'), form=find('.ea-chat'), input=find('.ea-chat textarea');
    if (!a.messages.length) {
      log.innerHTML='<div class="ea-empty">'+ico(a.icon)+'<strong></strong><small></small></div>';
      find('.ea-empty strong').textContent=chatReady?'Message '+a.name:'Connect '+a.name;
      find('.ea-empty small').textContent=chatReady?'Each message is sent independently. Only your typed text is shared.':
        a.local?'Open Connection to set an API address and model for chat.'+(lanRequest?'':' Use Website for a dashboard.'):'Open Connection to add your model and API key.';
    } else {
      for (const [role,text] of a.messages) {
        const bubble=document.createElement('div');
        bubble.className='ea-bubble '+role;
        const label=document.createElement('b');
        label.textContent=role==='user'?'You':a.name;
        bubble.append(label,text);
        log.append(bubble);
      }
      const clear=document.createElement('button');
      clear.type='button';
      clear.textContent='Clear chat';
      clear.disabled=!!pending;
      clear.onclick=()=>{a.messages=[];render();};
      log.append(clear);
      log.scrollTop=log.scrollHeight;
    }
    input.value=a.draft;
    input.disabled=!chatReady || !!pending;
    input.oninput=()=>{
      a.draft=input.value;
      form.querySelector('button').disabled=input.disabled || !a.draft.trim();
    };
    input.oninput();
    input.onkeydown=e=>{
      if (e.key==='Enter' && !e.shiftKey && !e.isComposing) {e.preventDefault();form.requestSubmit();}
    };
    form.onsubmit=e=>{
      e.preventDefault();
      if (chatReady && a.draft.trim()) request('Chat',{prompt:a.draft.trim()});
    };
  }

  // Expire the label in place so an open form or active draft is never rebuilt.
  function applyConnections(items,verifiedProvider) {
    for (const item of items || []) {
      const target=agents.find(p=>p.provider===item.provider);
      if (!target) continue;
      target.config=item;
      if (item.status!=='Verified' || verifiedProvider===target.provider) {
        clearTimeout(target.expiry);
        target.expiry=null;
      }
      if (item.status==='Verified' && !target.expiry) {
        target.expiry=setTimeout(()=>{
          target.expiry=null;
          target.config={...target.config,status:'Recheck'};
          const button=find('.ea-provider[data-id="'+target.provider+'"]');
          if (button&&mode==='api') {
            button.dataset.status='Recheck';
            button.querySelector('small').textContent='Recheck';
          }
        },300000);
      }
    }
  }

  async function request(op,data={}) {
    if (pending) return;
    const a=current, start=performance.now();
    diagnostic('DEBUG','Preparing AI operation '+op+'.');
    pending={Get:'Loading connections…',Save:'Saving connection…',Test:'Testing connection…',Open:'Opening web interface…',Chat:'Waiting for a reply…',PickApp:'Choosing app…',LaunchApp:'Opening app…',UnlinkApp:'Removing shortcut…',Website:'Opening website…',SaveWebsite:'Saving website…'}[op];
    a.notice=''; a.failed=false;
    const saving=op==='Save'||op==='SaveWebsite';
    a.saveFeedback=saving?{state:'pending',started:start,title:op==='Save'?'Save connection':'Save website'}:null;
    const controls=saving?[...root.querySelectorAll('button:enabled,input:enabled')]:[];
    if (saving) {
      controls.forEach(control=>control.disabled=true);
      updateNote(a);
    } else render();
    diagnostic('CONTEXT','Started AI operation '+op+'.');
    try {
      const result=await (lanRequest||window.agentRequest)(op,op==='Get'?{}:{provider:a.provider,...data});
      if (op==='Get' && !Array.isArray(result.providers)) throw Error('Could not load provider settings.');
      if(lanRequest&&result.providers){
        for(const item of agents)item.config={};
      }
      applyConnections(result.providers,op==='Test' || op==='Chat' ? a.provider : null);
      if(lanRequest&&op==='Get'&&!a.config.chatReady)current=agents.find(item=>item.config.chatReady)||agents.find(item=>item.config.provider)||a;
      if(['PickApp','LaunchApp','UnlinkApp','Website'].includes(op)&&!result.cancelled){
        if(op!=='Website')a.config.appName=result.appName||''
        a.notice=!nativeProfiles?'Simulated action only.':({PickApp:'App linked.',LaunchApp:'Launch requested.',UnlinkApp:'App unlinked.',Website:'Website requested in your default browser.'})[op]
      }
      if(op==='SaveWebsite')a.notice=data.webUrl?'Website saved.':'Website removed.'
      if(saving)a.saveFeedback.state='complete';
      if (op==='Get') ready=true;
      if (op==='Save') {settings=false; a.notice='Connection saved.'; a.messages=[];}
      if (op==='Test') a.notice=result.text || a.config.status;
      if (op==='Chat') {
        if (!result.text?.trim()) throw Error('The provider returned an empty reply.');
        a.messages.push(['user',data.prompt],['reply',result.text]);
        a.messages=a.messages.slice(-24);
        a.draft='';
      }
    } catch(error) {
      diagnostic('CONTEXT',op==='Get'?'ECC could not refresh provider connections. The displayed status may be outdated.':'The AI action did not return a confirmed result. Check its status before repeating it.');if(!error?.reported&&!error?.hostReported)diagnostic('ERROR','AI operation failed during '+op+'. Reopen AI Agents and check the provider connection and permissions.');
      a.failed=true;
      a.notice=error.message || 'Could not complete this request.';
      if(saving){
        a.saveFeedback.state=error.partial?'partial':error.stale?'stale':
          error.interrupted||error.name==='AbortError'?'interrupted':'failed';
        a.saveFeedback.journal=error.journal;
      }
      // Revocation already ended the session. A follow-up read would only
      // repeat the access failure and obscure the original request.
      if ((op==='Test'||op==='Chat')&&!window.eccLan?.ending) {
        try { applyConnections((await (lanRequest||window.agentRequest)('Get')).providers); }
        catch(refreshError){diagnostic(refreshError?.reported||refreshError?.hostReported?'CONTEXT':'ERROR','The provider status could not refresh. Check AI Agents before retrying.')}
      }
    } finally {
      pending='';
      diagnostic('PERF','Finished AI operation '+op+'.',performance.now()-start);
      if (saving && a.failed && controls.some(control=>root.contains(control))) {
        controls.forEach(control=>control.disabled=false);
        updateNote(a);
      } else {
        render();
        if (op==='Chat') find('.ea-chat textarea')?.focus();
      }
    }
  }

  window.eccAgents={hasDraft:()=>!!pending||agents.some(a=>a.draft.trim()),mountLan(container,transport){
    if(root===container&&lanRequest&&container.firstChild)return
    lanRequest=transport
    mode='api'
    this.mount(container)
  },mount(container){
    root=container;
    root.classList.add('ecc-agents');
    settings=false;
    if (pending) render();
    else request('Get');
  }};
})();

;globalThis.eccScriptTrace?.('finish','agents.js');

