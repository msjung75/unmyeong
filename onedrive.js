/* OneDrive app-folder sync. Authentication is handled by Microsoft's pinned MSAL build. */
(function(){
  'use strict';
  const C=window.SajuSyncCore, GRAPH='https://graph.microsoft.com/v1.0', SCOPES=['Files.ReadWrite.AppFolder'];
  const OD={account:null,client:null,pass:'',binding:null,folder:null,state:C.empty(),base:null,etags:{},busy:false,active:false,timer:null,dirty:false,retryAt:0,last:0,message:'원드라이브 연결 전',pending:false,epoch:0,need:false,ready:false,touched:false,hiddenAt:0,keyTag:null,keySeen:false,otherKey:null,switchTo:null,quiet:false,other:false,moving:false};
  const configId=()=>String(window.UNMYEONG_ONEDRIVE_CLIENT_ID||store.get('ug_od_client','')||'').trim().toLowerCase();
  const validId=id=>/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(id);
  const redirectUri=()=>new URL('onedrive-return.html',location.href).href;
  const clone=x=>JSON.parse(JSON.stringify(x));
  let authPromise=null;
  OD.room=store.get('ug_od_room','');
  const filePrefix=()=>OD.room?'link-'+OD.room+'-device-':'device-';
  // 같은 Microsoft 계정의 전용 폴더에 두는 연결 정보. 두 번째 기기는 이 파일로 코드 없이 이어진다.
  const KEYFILE='unmyeong-key.json';
  const tab={get:k=>{try{return sessionStorage.getItem(k);}catch(e){return null;}},set:(k,v)=>{try{v===null?sessionStorage.removeItem(k):sessionStorage.setItem(k,v);}catch(e){}}};
  const linked=()=>!!store.get('ug_od_linked',false),remembered=()=>!!store.get('ug_od_remember',false),paused=()=>!!store.get('ug_od_paused',false);
  const clock=t=>{const d=new Date(t),today=new Date().toDateString()===d.toDateString();return (today?'':(d.getMonth()+1)+'월 '+d.getDate()+'일 ')+d.toLocaleTimeString('ko-KR',{hour:'2-digit',minute:'2-digit'});};
  const lastText=()=>{const t=store.get('ug_od_last',0);return t?' · 마지막 동기화 '+clock(t):'';};
  function phase(){
    if(OD.active)return C.conflicts(OD.state).length?'conflict':'on';
    if(OD.starting||OD.busy)return 'wait';
    if(OD.other)return 'other';
    if(linked()&&remembered()&&paused())return 'paused';
    if(linked()&&remembered()&&!OD.lost)return OD.need?'login':'wait';
    return OD.ready?'off':'wait';
  }
  const ACT={other:'계정 고르기',off:'연결하기',login:'다시 연결',conflict:'확인하기',paused:'다시 켜기',on:'',wait:''};
  function paint(){
    const now=phase(),find=document.querySelector('#dash-find');
    if(find&&window.ugCloud&&!document.querySelector('.dash [data-od-status]'))find.insertAdjacentHTML('beforebegin',window.ugCloud.badge());
    document.querySelectorAll('[data-od-status]').forEach(e=>{e.textContent=OD.message;});
    document.querySelectorAll('[data-od-act]').forEach(e=>{e.textContent=ACT[now];e.hidden=!ACT[now];});
    document.querySelectorAll('.od-badge').forEach(e=>{e.dataset.phase=now;});
    if(OD.shown!==now){OD.shown=now;const box=document.getElementById('cloudSettings');if(box&&!box.contains(document.activeElement))refreshSettings();}
  }
  function status(message){OD.message=message;paint();}
  const say=e=>navigator.onLine===false||e instanceof TypeError||/fetch|network|aborted|timed out/i.test(e?.message||'')?'인터넷 연결을 확인해 주세요 · 기기에는 저장됩니다':e?.errorCode?(/cancel/.test(e.errorCode)?'로그인을 마치지 않았습니다. 다시 눌러 주세요':'Microsoft 로그인을 열지 못했습니다. 잠시 뒤 다시 눌러 주세요'):e?.message||'연결하지 못했습니다';
  function press(){const now=phase();if(now==='conflict')return conflictView();if(now==='other')return chooseAccount();if(now==='paused')return unpause();if(now==='off'||now==='login')return connect();go('settings');}
  function busyEditor(){const e=document.activeElement;return !!(e&&e.matches('input,textarea,[contenteditable=true]'))||!!document.querySelector('#modalBg.show,#cmpBg.show,#nowBg.show,#lockScreen.show');}
  function available(){if(!navigator.locks||!crypto.subtle)throw Error('최신 Chrome·Safari에서 다시 열어 주세요');if(settings.lock&&!sessionPw)throw Error('먼저 앱 잠금을 해제해 주세요');}
  function deviceId(){let id=store.get('ug_od_device','');if(!validId(id)){id=crypto.randomUUID();store.set('ug_od_device',id);}return id;}
  function accountHint(){const h=store.get('ug_od_account_hint',null);return h&&h.client===configId()?h:null;}
  function useAccount(client,account){
    OD.account=account;if(!account)return;
    client.setActiveAccount(account);
    store.set('ug_od_account_hint',{client:configId(),id:account.homeAccountId||'',username:account.username||''});
  }
  async function silentSession(client){
    const hint=accountHint();
    if(!hint?.username||!store.get('ug_od_linked',false)||store.get('ug_od_paused',false))return null;
    const response=await client.ssoSilent({scopes:SCOPES,loginHint:hint.username,redirectUri:redirectUri()});
    const a=response?.account;
    if(!a||(hint.id?a.homeAccountId!==hint.id:a.username?.toLowerCase()!==hint.username.toLowerCase()))throw Error('기존 원드라이브 계정으로 다시 연결해 주세요');
    useAccount(client,a);return response;
  }
  async function auth(){
    if(authPromise)return authPromise;
    authPromise=(async()=>{
      if(!validId(configId()))throw Error('최초 Microsoft 앱 등록이 필요합니다');
      if(!window.msal)throw Error('Microsoft 로그인 모듈을 불러오지 못했습니다');
      const client=new msal.PublicClientApplication({auth:{clientId:configId(),authority:'https://login.microsoftonline.com/common',redirectUri:redirectUri(),navigateToLoginRequestUrl:true,onRedirectNavigate:url=>{if(!OD.quiet)return true;location.replace(url);return false;}},cache:{cacheLocation:'localStorage'}});
      // 조용한 재로그인은 뒤로 가기 기록을 남기지 않는다.
      await client.initialize();let response=null;
      const wasQuiet=tab.get('ug_od_quiet')==='1';tab.set('ug_od_quiet',null);
      try{response=await client.handleRedirectPromise();}catch(e){/* 로그인을 취소했거나 저절로 이어지지 않은 경우. 기록은 그대로 두고 버튼을 보인다. */}
      if(wasQuiet){store.set('ug_od_auto_fail',response?.account?0:Date.now());if(response?.account)store.set('ug_od_frame','no');}
      OD.client=client;
      const hint=accountHint(),accounts=client.getAllAccounts?.()||[client.getActiveAccount()].filter(Boolean);
      const cached=hint?accounts.find(a=>hint.id?a.homeAccountId===hint.id:a.username?.toLowerCase()===hint.username.toLowerCase()):(accounts.length===1?accounts[0]:null);
      useAccount(client,response?.account||cached||(!hint?client.getActiveAccount():null));
      if(!OD.account&&store.get('ug_od_frame','')!=='no'){try{await silentSession(client);}catch(e){/* A blocked silent session never opens an interactive login on startup. */}}
      if(OD.account)OD.need=false;
      goBack();
      return client;
    })().catch(e=>{authPromise=null;throw e;});
    return authPromise;
  }
  async function token(){
    const client=await auth();if(!OD.account){if(linked())OD.need=true;throw Error('Microsoft 로그인이 필요합니다');}
    // 숨은 창 로그인이 막힌 브라우저에서는 기다리지 않고 바로 다음 방법으로 넘어간다.
    const blocked=store.get('ug_od_frame','')==='no';
    try{const t=(await client.acquireTokenSilent({account:OD.account,scopes:SCOPES,redirectUri:redirectUri(),...(blocked?{cacheLookupPolicy:2}:{})})).accessToken;OD.need=false;return t;}
    catch(e){
      const ended=e instanceof msal.InteractionRequiredAuthError||/no_account_error|invalid_grant|no_tokens_found|refresh_token_expired|timed_out|timeout/.test(e.errorCode||'');
      if(ended){
        if(!blocked)try{const recovered=await silentSession(client);if(recovered?.accessToken){OD.need=false;return recovered.accessToken;}}catch(ignore){}
        if(navigator.onLine!==false){OD.active=false;OD.need=true;throw Error('로그인 기간이 끝났습니다'+lastText());}
      }
      throw Error('Microsoft 로그인 연결을 확인해 주세요');
    }
  }
  async function graph(path,options={}){
    const url=path.startsWith('/')?GRAPH+path:path;
    if(!url.startsWith(GRAPH+'/'))throw Error('허용하지 않은 원드라이브 주소입니다');
    const access=await token();
    const r=await fetch(url,{...options,headers:{...options.headers,Authorization:'Bearer '+access},redirect:'error',signal:AbortSignal.timeout(25000)});
    if(r.status===429||r.status===503){const delay=Math.max(10,Number(r.headers.get('Retry-After'))||30);OD.retryAt=Date.now()+delay*1000;throw Error('원드라이브 요청이 많아 잠시 후 다시 시도합니다');}
    if(r.status===401){OD.active=false;OD.need=true;throw Error('Microsoft에 다시 로그인해 주세요');}
    if(r.status===409)throw Object.assign(Error('같은 이름의 파일이 이미 있습니다'),{taken:true});
    if(!r.ok)throw Error(r.status===403?'원드라이브 앱 폴더 권한을 확인해 주세요':r.status===507?'원드라이브 용량이 부족합니다':'원드라이브 응답 오류 ('+r.status+')');
    return r.json();
  }
  async function seal(value){
    const salt=b64(crypto.getRandomValues(new Uint8Array(16)));
    return {app:'unmyeong-sync',v:1,salt,...await encryptData(value,OD.pass,salt)};
  }
  async function unseal(payload){
    if(payload?.app!=='unmyeong-sync'||payload.v!==1||!payload.salt||!payload.iv||!payload.ct||payload.ct.length>16000000)throw Error('동기화 파일 형식을 확인해 주세요');
    try{return await decryptData(payload,OD.pass,payload.salt);}catch(e){throw Error('동기화 암호가 다릅니다. 두 기기에 같은 암호를 입력해 주세요');}
  }
  function cacheKey(){return 'onedrive-sync:'+OD.binding+(OD.room?':'+OD.room:'');}
  async function loadCache(){const encrypted=await idbGet(cacheKey());return encrypted?await unseal(encrypted):null;}
  async function cache(){
    const payload=await seal({state:OD.state,base:OD.base,etags:OD.etags});
    if(!await idbSet(cacheKey(),payload))throw Error('동기화 대기 기록을 이 기기에 저장하지 못했습니다');
  }
  function captureLocal(){
    // base holds only versions shown to this tab; remote changes do not acknowledge themselves.
    const result=C.capture(OD.state,OD.base||{},people,deviceId());
    OD.state=result.state;OD.base=result.base;if(result.changed)OD.dirty=true;
  }
  async function downloadItem(item){
    let meta=await graph('/me/drive/items/'+encodeURIComponent(item.id));
    let download=meta['@microsoft.graph.downloadUrl']||item['@microsoft.graph.downloadUrl'];
    if(!download){
      const extra=await graph('/me/drive/items/'+encodeURIComponent(item.id)+'?$select='+encodeURIComponent('id,eTag,size,@microsoft.graph.downloadUrl'));
      download=extra['@microsoft.graph.downloadUrl'];meta={...meta,...extra};
    }
    if(!download||new URL(download).protocol!=='https:')throw Error('안전한 다운로드 주소를 받지 못했습니다');
    // Preauthenticated download URL must NOT receive the Graph bearer token.
    const r=await fetch(download,{credentials:'omit',referrerPolicy:'no-referrer',signal:AbortSignal.timeout(25000)});
    if(!r.ok)throw Error('다른 기기의 기록을 읽지 못했습니다');
    const text=await r.text();if(text.length>12000000)throw Error('동기화 파일 크기 초과');
    return {meta,text};
  }
  async function listFolder(){
    let next='/me/drive/items/'+encodeURIComponent(OD.folder)+'/children?$top=200';const items=[];
    while(next){const page=await graph(next);items.push(...(page.value||[]));next=page['@odata.nextLink']||null;}
    return items;
  }
  function parseKey(text){try{const k=JSON.parse(text);return k?.app==='unmyeong-key'&&k.v===1&&/^[0-9a-f]{24}$/.test(k.room)&&/^(?:[2-9a-hjkmnp-z]{12}|[0-9a-f]{24})$/.test(k.pass)?{room:k.room,pass:k.pass}:null;}catch(e){return null;}}
  async function readKey(items){
    const item=(items||await listFolder()).find(i=>i.name===KEYFILE);if(!item)return null;
    const key=parseKey((await downloadItem(item)).text);if(key)key.tag=item.eTag;return key;
  }
  async function writeKey(room,pass){
    const path='/me/drive/items/'+encodeURIComponent(OD.folder)+':/'+KEYFILE+':/content',options={method:'PUT',headers:{'Content-Type':'application/json'},body:JSON.stringify({app:'unmyeong-key',v:1,room,pass})};
    // 두 기기가 동시에 처음 연결해도 먼저 만든 쪽을 함께 쓴다.
    try{await graph(path+'?@microsoft.graph.conflictBehavior=fail',options);}catch(e){if(!await readKey()){if(e.taken||OD.need)throw e;await graph(path,options);}}
    const key=await readKey();if(!key)throw Error('연결 정보를 저장하지 못했습니다. 잠시 뒤 다시 눌러 주세요');return key;
  }
  async function noticeKey(item){
    OD.keySeen=true;if(OD.keyTag===item.eTag)return;
    const key=parseKey((await downloadItem(item)).text);OD.keyTag=item.eTag;OD.otherKey=null;OD.switchTo=null;
    if(!key)return;
    if(key.room===OD.room&&key.pass===OD.pass){store.set('ug_od_viakey',true);return;}
    // 코드 없이 이어진 기기끼리는 저절로 같은 묶음으로 모인다. 예전 방식으로 이어진 기기는 묻고 옮긴다.
    if(store.get('ug_od_viakey',false))OD.switchTo=key;else OD.otherKey=key;
  }
  async function readCloud(){
    let next='/me/drive/items/'+encodeURIComponent(OD.folder)+'/children?$top=200';const updates=[];let matched=0,keyItem=null;
    while(next){
      const page=await graph(next);
      for(const item of page.value||[]){
        if(item.name===KEYFILE)keyItem=item;
        if(!new RegExp('^'+filePrefix()+'[0-9a-f-]{36}\\.json$','i').test(item.name||''))continue;matched++;
        if(item.size>12000000)throw Error('동기화 파일이 너무 큽니다. 백업 후 확인해 주세요');
        if(OD.etags[item.id]===item.eTag)continue;
        const {meta,text}=await downloadItem(item);
        const state=await unseal(JSON.parse(text));C.validate(state);updates.push({state,id:item.id,etag:meta.eTag});
      }
      next=page['@odata.nextLink']||null;
    }
    OD.remoteFiles=matched;
    // Commit only after every changed file has been decoded successfully.
    for(const u of updates){OD.state=C.merge(OD.state,u.state);OD.etags[u.id]=u.etag;}
    if(keyItem)await noticeKey(keyItem);else OD.keySeen=false;
  }
  async function applyCloud(){
    if(busyEditor()){OD.pending=true;return false;}
    const projection=C.projected(OD.state),old=new Map(people.map(p=>[p.id,p]));
    const disputed=new Set(C.conflicts(OD.state).map(c=>c.pid));
    const next=projection.people.map(p=>({...((disputed.has(p.id)&&old.has(p.id))?old.get(p.id):p),...(old.get(p.id)?.recs?{recs:old.get(p.id).recs}:{}),...(old.get(p.id)?.viewedAt?{viewedAt:old.get(p.id).viewedAt}:{})}));
    next.push(...people.filter(p=>p._temp||p.id==='sample1'));
    for(const pid of disputed)if(old.has(pid)&&OD.base?.[pid])projection.base[pid]=OD.base[pid];
    OD.base=projection.base;OD.pending=false;
    if(C.stable(C.personMap(next))!==C.stable(C.personMap(people))){
      people=next;OD.applying=true;
      try{if(!await savePeople())throw Error('받은 기록을 기기에 저장하지 못했습니다');}finally{OD.applying=false;}
      render();
    }
    return true;
  }
  function schedule(delay=8000){clearTimeout(OD.timer);if(OD.active)OD.timer=setTimeout(()=>cycle(),Math.max(delay,OD.retryAt-Date.now()));}
  async function cycle(leaving=false){
    if(!OD.active||OD.busy||(document.visibilityState==='hidden'&&leaving!==true))return;
    if(Date.now()<OD.retryAt){schedule();return;}
    OD.busy=true;const epoch=OD.epoch;
    try{
      available();
      await navigator.locks.request('unmyeong-onedrive-sync',async()=>{
        if(epoch!==OD.epoch||!OD.active)return;
        const local=await loadCache()||(OD.initializing?OD.carried:null);OD.carried=null;
        if(local){OD.state=C.merge(OD.state,local.state);if(OD.base===null)OD.base=local.base||{};OD.etags={...local.etags,...OD.etags};}
        if(OD.initializing){
          // A settings tab may have been left open while another tab saved new records.
          // Read the latest durable local copy under the same lock before the first capture.
          if(typeof _persistQueue!=='undefined')await _persistQueue;
          let saved=store.get('ug_people',null);
          if(settings.lock&&sessionPw){const encrypted=store.get('ug_people_enc',null);if(encrypted?.ct)saved=(await decryptData(encrypted,sessionPw,encrypted.salt)).people;}
          if(Array.isArray(saved))people=saved.concat(people.filter(p=>p._temp));
          OD.base=local?.base||{};OD.initializing=false;
        }
        captureLocal();await cache();
        await readCloud();
        if(epoch!==OD.epoch||!OD.active)return;
        captureLocal();await cache();
        const before=C.stable(OD.state);
        // Each browser installation owns a separate file. Web Locks serialize its tabs.
        const blob=await seal(OD.state);const body=JSON.stringify(blob);
        if(body.length>12000000)throw Error('동기화 용량이 커졌습니다. 백업 후 확인이 필요합니다');
        if(OD.dirty||before!==OD.uploaded){
          const item=await graph('/me/drive/items/'+encodeURIComponent(OD.folder)+':/'+filePrefix()+deviceId()+'.json:/content',{method:'PUT',headers:{'Content-Type':'application/json'},body});
          OD.uploaded=before;OD.dirty=false;if(item.id&&item.eTag)OD.etags[item.id]=item.eTag;
        }
        if(epoch!==OD.epoch||!OD.active)return;
        // Include keystrokes made while the upload was in flight before projecting remote state.
        captureLocal();await applyCloud();await cache();OD.last=Date.now();if(OD.last-store.get('ug_od_last',0)>30000||OD.last<store.get('ug_od_last',0))store.set('ug_od_last',OD.last);
        const count=C.conflicts(OD.state).length;
        status(count?'동시 수정 '+count+'건 · 두 기록 보존됨':OD.pending?'편집을 마치면 다른 기기 기록 반영':OD.dirty?'추가 변경 전송 대기':'명식 '+Object.keys(C.personMap(people)).length+'개 동기화됨 · '+new Date(OD.last).toLocaleTimeString('ko-KR',{hour:'2-digit',minute:'2-digit'}));
      });
    }catch(e){status(navigator.onLine===false?'오프라인 · 기기에 저장 후 연결되면 전송':say(e));}
    finally{OD.busy=false;paint();schedule(OD.dirty?2500:8000);}
    if(OD.need)autoLogin();
    else if(OD.switchTo&&OD.active&&!OD.starting){const key=OD.switchTo;OD.switchTo=null;await join(key);}
  }
  function goBack(){
    let back=null;try{back=JSON.parse(tab.get('ug_od_back')||'null');}catch(e){}
    if(!back)return;tab.set('ug_od_back',null);
    if(typeof back.v==='string'&&back.v){view=back.v;if(people.some(p=>p.id===back.pid))currentId=back.pid;try{history.replaceState({v:view,pid:currentId},'');}catch(e){}}
    if(!settings.lock||sessionPw)render();
  }
  async function goLogin(quiet=false,pick=false){
    const client=await auth(),hint=pick?null:accountHint();
    tab.set('ug_od_back',JSON.stringify({v:typeof view==='string'?view:'',pid:typeof currentId==='undefined'?null:currentId}));
    OD.quiet=quiet;if(quiet){tab.set('ug_od_quiet','1');store.set('ug_od_auto_at',Date.now());}
    try{await client.loginRedirect({scopes:SCOPES,...(hint?.username?{loginHint:hint.username}:{}),...(quiet?{prompt:'none'}:hint?.username?{}:{prompt:'select_account'}),redirectUri:redirectUri(),redirectStartPage:new URL('./',location.href).href});}
    catch(e){OD.quiet=false;tab.set('ug_od_quiet',null);tab.set('ug_od_back',null);throw e;}
  }
  // 로그인 기간(하루)이 끝났으면, 앱을 막 열었고 아직 아무것도 누르지 않았을 때만 Microsoft에 저절로 다녀온다.
  async function autoLogin(){
    const editing=document.activeElement,now=Date.now();
    if(!OD.need||OD.touched||!OD.client||!accountHint()?.username||!linked()||!remembered()||paused())return false;
    if(window.top!==window.self||document.visibilityState==='hidden'||navigator.onLine===false||location.hash||(settings.lock&&sessionPw))return false;
    if(now-store.get('ug_od_auto_at',0)<30*60000||now-store.get('ug_od_auto_fail',0)<12*3600000)return false;
    if(window._rec||window._unsavedRecording||document.querySelector('.modal-bg.show,.graph-bg.show,#modalBg.show,#cmpBg.show,#nowBg.show,#graphBg.show,#infoBg.show,#setupGate.show'))return false;
    if(editing&&editing.id!=='lockPw'&&editing.matches?.('input,textarea,[contenteditable=true]'))return false;
    try{
      // 인터넷이 실제로 되는지 먼저 확인해, 연결이 안 될 때 앱 화면을 떠나지 않게 한다.
      const r=await fetch('https://login.microsoftonline.com/common/v2.0/.well-known/openid-configuration',{credentials:'omit',cache:'no-store',signal:AbortSignal.timeout(4000)});if(!r.ok)return false;
      await flushNotebook();if(!settings.lock&&people.length&&!await savePeople())return false;
      if(OD.touched)return false;
      status('Microsoft에 다시 연결하는 중');await goLogin(true);return true;
    }catch(e){return false;}
  }
  async function connect(){
    if(OD.starting||OD.busy||OD.connecting)return;OD.connecting=true;
    try{
      available();
      const entered=document.getElementById('od-client-id')?.value.trim();
      if(entered){if(!validId(entered))throw Error('Microsoft 앱 ID 형식을 확인해 주세요');if(entered!==configId()){store.set('ug_od_client',entered);authPromise=null;}}
      await flushNotebook();if(!await savePeople())throw Error('먼저 이 기기의 기록 저장을 확인해 주세요');
      status('원드라이브에 연결하는 중');
      await auth();tab.set('ug_od_intent','1');
      if(OD.account&&!OD.need){try{await token();await settle();return;}catch(e){if(!OD.need&&OD.account)throw e;}}
      await goLogin();
    }catch(e){tab.set('ug_od_intent',null);status(say(e));toast(OD.message);}
    finally{OD.connecting=false;paint();}
  }
  const login=connect;
  // 같은 계정이라도 Microsoft가 번호의 대소문자나 앞자리 0을 다르게 주거나, 전용 폴더가 지워졌다가 새로 생기면 번호가 달라진다.
  const driveOf=binding=>{const [client,drive]=String(binding||'').split(':');return client&&drive?client.toLowerCase()+':'+drive.toLowerCase().replace(/^0+(?=.)/,''):'';};
  const bindingOf=folder=>configId()+':'+folder.parentReference.driveId+':'+folder.id;
  function checkDrive(folder){
    const previous=store.get('ug_od_binding',null);
    if(OD.moving||!previous||driveOf(previous)===driveOf(bindingOf(folder))){OD.other=false;return;}
    OD.other=true;throw Error(OTHER);
  }
  const OTHER='전에 연결한 것과 다른 Microsoft 계정입니다. 어느 계정을 쓸지 골라 주세요';
  function chooseAccount(){
    const n=Object.keys(C.personMap(people)).length,name=esc(OD.account?.username||'지금 로그인한 계정');
    _openInfo('<div class="info-title"><div><div class="it-name">어느 계정을 쓰시겠습니까?</div><div class="it-sub">지금 로그인: '+name+'</div></div></div>',
      '<button class="btn-primary" style="width:100%;margin-top:8px" onclick="ugCloud.previousAccount()">전에 쓰던 계정으로 로그인</button>'
      +'<p class="section-hint">다른 기기와 함께 쓰던 기록이 그대로 이어집니다.</p>'
      +'<button class="btn-ghost" style="width:100%;margin-top:14px" onclick="ugCloud.switchAccount()">사본을 저장하고 이 계정으로 바꾸기</button>'
      +'<p class="section-hint">이 기기의 명식 '+n+'개와 메모를 '+name+' 원드라이브로 옮겨 새로 시작합니다. 전에 쓰던 계정의 파일은 지우지 않습니다. 그 계정에만 있고 이 기기에 없는 기록은 넘어오지 않습니다. 다른 기기도 이 계정으로 다시 연결해야 합니다.</p>');
  }
  async function previousAccount(){
    try{closeInfo();await flushNotebook();if(!await savePeople())throw Error('먼저 이 기기의 기록 저장을 확인해 주세요');OD.moving=false;tab.set('ug_od_intent','1');await goLogin(false,true);}
    catch(e){tab.set('ug_od_intent',null);status(say(e));toast(OD.message);}
  }
  async function switchAccount(){
    if(OD.active||OD.starting||OD.busy||OD.connecting)return;OD.connecting=true;
    try{
      available();closeInfo();await flushNotebook();
      if(!OD.account||!await savePeople())throw Error('먼저 이 기기의 기록 저장을 확인해 주세요');
      // 바꾸기 전 모습을 기기 안에도, 파일로도 남긴다. 예전 연결 정보는 새 연결이 끝날 때까지 건드리지 않는다.
      if(!await idbSet('onedrive-before-switch',{at:Date.now(),binding:store.get('ug_od_binding',null),payload:await buildPayload()}))throw Error('사본을 만들지 못해 바꾸지 않았습니다');
      await exportData();
      OD.moving=true;OD.other=false;status('새 계정으로 옮기는 중');await token();await settle();
    }catch(e){OD.moving=false;if(!OD.need&&!OD.active)OD.other=!!store.get('ug_od_binding',null);status(say(e));toast(OD.message);}
    finally{OD.connecting=false;paint();}
  }
  async function keepOldLink(){
    // 원래 계정으로 돌아올 때 코드를 다시 묻지 않도록, 예전 연결을 그 드라이브 이름으로 남겨 둔다.
    const saved=await idbGet(REMEMBER),previous=store.get('ug_od_binding',null);
    if(saved&&previous&&saved.binding===previous)await idbSet(REMEMBER+':'+driveOf(previous),{...saved,room:store.get('ug_od_room',''),via:store.get('ug_od_viakey',false)});
  }
  async function useOldLink(folder){
    const kept=await idbGet(REMEMBER+':'+driveOf(bindingOf(folder)));if(!kept||kept.client!==configId()||kept.account!==accountId())return false;
    const pass=new TextDecoder().decode(await crypto.subtle.decrypt({name:'AES-GCM',iv:kept.iv},kept.key,kept.ct)),room=OD.room,via=store.get('ug_od_viakey',false);
    OD.room=kept.room||'';OD.keyTag=null;OD.pairing=true;store.set('ug_od_viakey',!!kept.via);
    try{if(await start(pass,false))return true;OD.room=room;store.set('ug_od_viakey',via);return false;}finally{OD.pairing=false;}
  }
  async function openFolder(){
    const folder=await graph('/me/drive/special/approot');if(!folder.id||!folder.parentReference?.driveId)throw Error('원드라이브 앱 폴더를 확인하지 못했습니다');
    OD.folder=folder.id;return folder;
  }
  // 로그인한 뒤의 일: 이 기기가 기억한 연결 → 폴더의 연결 정보 → 처음이면 새로 만들기
  async function settle(){
    tab.set('ug_od_intent',null);
    if(OD.active){await cycle();return;}
    if(linked()&&remembered()&&!OD.lost&&!OD.moving){
      store.set('ug_od_paused',false);OD.need=false;await resume();
      if(OD.active)toast('원드라이브에 다시 연결했습니다');return;
    }
    const folder=await openFolder();checkDrive(folder);const items=await listFolder(),key=await readKey(items);
    if(key){if(await join(key))toast('연결했습니다. 명식 '+Object.keys(C.personMap(people)).length+'개를 함께 씁니다');return;}
    if(await useOldLink(folder)){toast('예전 연결을 다시 이었습니다');return;}
    if(items.some(i=>/^(?:link-[0-9a-f]+-)?device-[0-9a-f-]{36}\.json$/i.test(i.name||''))){askOlder();return;}
    await startFresh();
  }
  async function startFresh(){
    try{
      if(typeof closeInfo==='function')closeInfo();
      const raw=shortLinkCode(),made=await writeKey(await roomOf(raw),raw);
      if(await join(made))toast('연결했습니다. 이제 적을 때마다 저절로 저장합니다');
    }catch(e){status(say(e));toast(OD.message);}
  }
  function askOlder(){
    status('이미 쓰는 기기와 이어 주세요');
    _openInfo('<div class="info-title"><div><div class="it-name">이미 쓰는 기기가 있습니다</div><div class="it-sub">그 기기에서 한 번만 허락하면 됩니다</div></div></div>',
      '<div class="guide"><ol><li>이미 연결한 기기에서 운명공부를 엽니다</li><li><b>설정 → 다른 기기 추가</b>를 누릅니다</li><li>여기로 돌아와 아래 버튼을 누릅니다</li></ol></div>'
      +'<button class="btn-primary" style="width:100%;margin-top:12px" onclick="closeInfo();ugCloud.login()">추가했습니다 · 이어서 연결</button>'
      +'<details style="margin-top:14px"><summary>연결 코드가 있습니다</summary><p class="section-hint">직접 정한 암호를 쓰셨다면 <b>설정 → 연결 관리 → 예전 암호로 잇기</b>를 이용해 주세요.</p><div class="pw-row"><input id="od-code-ask" aria-label="연결 코드" autocomplete="off" autocapitalize="off" spellcheck="false" placeholder="예: ABCD-EFGH-JKMP"><button onclick="ugCloud.joinLink(document.getElementById(\'od-code-ask\').value)">연결</button></div></details>'
      +'<details style="margin-top:10px"><summary>예전 기기를 쓸 수 없습니다</summary><p class="section-hint">이 기기에 있는 기록으로 새로 시작합니다. 원드라이브에 있던 예전 파일은 지우지 않지만, 여기로 불러오지는 못합니다.</p><button class="btn-ghost" onclick="ugCloud.startFresh()">이 기기부터 새로 시작</button></details>');
  }
  async function addDevice(){
    if(!OD.active||OD.busy){toast('동기화가 끝난 뒤 다시 눌러 주세요');return;}
    try{
      if(OD.otherKey){const key=OD.otherKey;OD.otherKey=null;if(await join(key))toast('두 쪽 기록을 모두 모았습니다');return;}
      let key=await readKey();
      if(!key){
        // 직접 정한 예전 암호는 다른 곳에서도 쓸 수 있으므로 원드라이브에 적지 않고, 새 연결로 옮긴다.
        const own=OD.room&&/^(?:[2-9a-hjkmnp-z]{12}|[0-9a-f]{24})$/.test(OD.pass),raw=own?OD.pass:shortLinkCode();
        key=await writeKey(own?OD.room:await roomOf(raw),raw);
      }
      if(key.room!==OD.room||key.pass!==OD.pass){if(!await join(key))return;}
      store.set('ug_od_viakey',true);OD.keySeen=true;OD.otherKey=null;refreshSettings();
      _openInfo('<div class="info-title"><div><div class="it-name">다른 기기를 추가할 수 있습니다</div></div></div>','<div class="guide"><ol><li>다른 기기에서 운명공부를 엽니다</li><li>홈의 <b>원드라이브 연결하기</b>를 누르고 같은 Microsoft 계정으로 로그인합니다</li></ol><div class="gnote">코드는 필요 없습니다. 이 Microsoft 계정으로 로그인할 수 있는 사람은 기록을 볼 수 있습니다.</div></div>');
    }catch(e){status(say(e));toast(OD.message);}
  }
  async function roomOf(raw){
    const digest=await crypto.subtle.digest('SHA-256',new TextEncoder().encode(raw));
    return Array.from(new Uint8Array(digest),n=>n.toString(16).padStart(2,'0')).join('').slice(0,24);
  }
  async function join(key){
    if(OD.busy||OD.starting){toast('진행 중인 동기화가 끝난 뒤 눌러 주세요');return false;}
    await flushNotebook();if(!await savePeople())throw Error('먼저 이 기기의 기록 저장을 확인해 주세요');
    const before={room:OD.room,pass:OD.pass,active:OD.active,via:store.get('ug_od_viakey',false)};
    OD.active=false;clearTimeout(OD.timer);OD.epoch++;OD.room=key.room;OD.pairing=true;OD.keyTag=key.tag||null;OD.otherKey=null;OD.switchTo=null;
    // start() 안의 첫 동기화가 같은 파일을 다시 읽지 않도록 먼저 표시한다.
    store.set('ug_od_viakey',true);
    try{
      const ok=await start(key.pass,false);
      if(!ok){OD.room=before.room;store.set('ug_od_viakey',before.via);if(before.active&&before.pass){OD.keyTag=null;OD.pairing=false;await start(before.pass,true);}return false;}
      OD.keySeen=true;refreshSettings();return true;
    }finally{OD.pairing=false;}
  }
  const REMEMBER='onedrive-remembered-device';
  const accountId=()=>OD.account?.homeAccountId||OD.account?.username||'';
  async function remember(){
    if(!OD.active||!OD.pass)throw Error('먼저 동기화를 연결해 주세요');
    const key=await crypto.subtle.generateKey({name:'AES-GCM',length:256},false,['encrypt','decrypt']);
    const iv=crypto.getRandomValues(new Uint8Array(12));
    const ct=await crypto.subtle.encrypt({name:'AES-GCM',iv},key,new TextEncoder().encode(OD.pass));
    if(!await idbSet(REMEMBER,{key,iv,ct,account:accountId(),client:configId(),binding:OD.binding}))throw Error('이 기기에 암호를 기억하지 못했습니다');
    store.set('ug_od_remember',true);OD.lost=false;store.set('ug_od_paused',false);
  }
  async function rememberCurrent(){try{await remember();status('이 기기에서 기억함 · 다음부터 자동 연결');refreshSettings();}catch(e){toast(e.message);}}
  function again(){clearTimeout(OD.again);OD.again=setTimeout(()=>resume(),20000);}
  async function resume(){
    if(OD.active||OD.starting||OD.busy||!remembered()||paused()||(settings.lock&&!sessionPw))return;
    try{
      await auth();if(!OD.account){OD.need=true;status('Microsoft 로그인이 필요합니다'+lastText());await autoLogin();return;}
      const saved=await idbGet(REMEMBER);
      if(saved&&saved.client===configId()&&saved.account!==accountId()){OD.other=true;status(OTHER);return;}
      if(!saved||saved.client!==configId()||saved.account!==accountId()||saved.binding!==store.get('ug_od_binding',null)){OD.lost=true;status('저장된 연결을 확인해 주세요. 다시 연결하면 이어집니다');return;}
      const pass=new TextDecoder().decode(await crypto.subtle.decrypt({name:'AES-GCM',iv:saved.iv},saved.key,saved.ct));
      if(await start(pass,true))return;
      if(OD.need)await autoLogin();else if(!OD.other)again();
    }catch(e){status('자동 연결하지 못했습니다. 잠시 뒤 다시 시도합니다');again();}
  }
  function unpause(){store.set('ug_od_paused',false);status('원드라이브에 연결하는 중');return resume();}
  async function disconnect(){
    await pause();
    store.set('ug_od_remember',false);
    if(!await idbDel(REMEMBER)){status('저장된 암호 삭제 실패 · 다시 연결 해제를 눌러 주세요');return;}
    if(OD.client)await OD.client.clearCache();
    store.set('ug_od_account_hint',null);store.set('ug_od_viakey',false);
    OD.account=null;OD.pass='';OD.need=false;OD.other=false;OD.moving=false;OD.keyTag=null;OD.keySeen=false;OD.otherKey=null;OD.switchTo=null;
    // Retain the account binding and old-file guard to prevent stale data restoration.
    status('연결 해제됨 · 저장된 동기화 암호 삭제됨');refreshSettings();
  }
  async function start(savedPass=null,automatic=false){
    if(OD.busy||OD.starting)return;OD.starting=true;
    try{
      available();await auth();if(!OD.account)throw Error('Microsoft에 먼저 로그인해 주세요');
      const field=document.getElementById('od-pass');const pass=typeof savedPass==='string'?savedPass:field?.value||'';
      const keep=!!OD.pairing||automatic||!!document.getElementById('od-remember')?.checked;
      if(pass.length<8)throw Error('두 기기에서 사용할 같은 동기화 암호를 8자 이상 입력해 주세요');
      OD.pass=pass;if(field){field.value='';field.blur();}
      const folder=await openFolder();
      checkDrive(folder);
      const binding=bindingOf(folder),previous=store.get('ug_od_binding',null);
      OD.binding=binding;OD.carried=null;OD.state=C.empty();OD.base=null;OD.etags={};OD.uploaded=null;OD.last=0;
      await flushNotebook();OD.initializing=true;
      let local=await loadCache();
      if(!local&&previous&&previous!==binding&&driveOf(previous)===driveOf(binding)){
        // 폴더만 새로 생긴 경우: 이 기기가 알던 순서와 삭제 기록을 이어받고, 파일 표시는 새 폴더에 맞게 비운다.
        OD.binding=previous;try{local=await loadCache();if(local)local={...local,etags:{}};}catch(e){local=null;}OD.binding=binding;if(local)OD.carried=local;
      }
      if(local){C.validate(local.state);OD.state=local.state;OD.base=local.base||{};OD.etags=local.etags||{};}
      // Verify the password against all remote changes before any new cloud write.
      await readCloud();
      if(OD.joining&&!OD.remoteFiles)throw Error('이 연결 코드의 기록이 없습니다. 휴대폰에서 연결 완료 후 코드를 다시 확인해 주세요');
      if(OD.moving)await keepOldLink();
      OD.active=true;OD.epoch++;OD.moving=false;OD.other=false;store.set('ug_od_binding',binding);store.set('ug_od_linked',true);
      store.set('ug_od_paused',false);store.set('ug_od_room',OD.room);
      if(keep)await remember();else {store.set('ug_od_remember',false);await idbDel(REMEMBER);}
      status('연결됨 · 첫 동기화 중');render();await cycle();return true;
    }catch(e){OD.active=false;OD.pass='';status(say(e));if(!automatic)toast(OD.message);refreshSettings();return false;}
    finally{OD.starting=false;paint();}
  }
  function shortLinkCode(){const alphabet='23456789abcdefghjkmnpqrstuvwxyz';let code='';while(code.length<12){for(const n of crypto.getRandomValues(new Uint8Array(24))){if(n<240&&code.length<12)code+=alphabet[n%30];}}return code;}
  async function pair(create,typed){
    if(OD.busy||OD.starting){toast('진행 중인 동기화가 끝난 뒤 눌러 주세요');return;}
    try{
      await auth();if(!OD.account){toast('먼저 Microsoft 계정을 연결해 주세요');return;}
      const raw=create?shortLinkCode():(typeof typed==='string'?typed:document.getElementById('od-link-code')?.value||'').replace(/[\s-]/g,'').toLowerCase();
      if(!/^[0-9a-f]{24}$/.test(raw)&&!/^[2-9a-hjkmnp-z]{12}$/.test(raw))throw Error('휴대폰의 12자리 연결 코드를 입력해 주세요. 이전 24자리 코드도 사용할 수 있습니다');
      const room=await roomOf(raw);
      await flushNotebook();if(!await savePeople())throw Error('먼저 이 기기의 기록 저장을 확인해 주세요');
      // Preserve the entire old connection cache and all old cloud files.
      const previousRoom=OD.room,via=store.get('ug_od_viakey',false);OD.active=false;clearTimeout(OD.timer);OD.epoch++;
      OD.room=room;OD.pairing=true;OD.joining=!create;OD.keyTag=null;store.set('ug_od_viakey',false);
      const ok=await start(raw,false);
      if(!ok){OD.room=previousRoom;store.set('ug_od_viakey',via);return;}
      if(!create&&typeof typed==='string')closeInfo();
      refreshSettings();if(create&&OD.last)showCode();
    }catch(e){toast(e.message);status(e.message);}
    finally{OD.pairing=false;OD.joining=false;}
  }
  function showCode(){
    if(!OD.active||!OD.room||!OD.pass){toast('연결을 완료한 뒤 확인해 주세요');return;}
    const code=OD.pass.length===12?OD.pass.toUpperCase().match(/.{1,4}/g).join('-'):OD.pass.match(/.{1,6}/g).join('-');
    _openInfo('패드 연결 코드','<p>패드에서 같은 Microsoft 계정으로 로그인하고 아래 코드를 한 번 입력하세요.</p><p style="font-size:22px;letter-spacing:1px;word-break:break-all;user-select:all;padding:16px;background:#eef3f7;border-radius:12px">'+esc(code)+'</p><p class="section-hint">이 코드는 기록을 여는 열쇠입니다. 본인 기기에만 입력하세요. 연결 후에는 자동으로 기억합니다.</p>');
  }
  async function pause(){
    OD.active=false;OD.epoch++;clearTimeout(OD.timer);store.set('ug_od_paused',true);
    // An already sent request may finish; its completion cannot apply to the local UI.
    OD.pass='';status('동기화 일시 정지 · 기록은 기기에 저장');refreshSettings();
  }
  async function resolve(pid,versionId,all){
    if(!OD.active||OD.busy){toast('동기화를 연결하고 잠시 뒤 다시 눌러 주세요');return;}
    try{
      await navigator.locks.request('unmyeong-onedrive-sync',async()=>{
        const cacheValue=await loadCache();if(cacheValue)OD.state=C.merge(OD.state,cacheValue.state);
        captureLocal();const versions=OD.state.records[pid]?.versions,index=versions?.findIndex(v=>v.actor+':'+v.seq===versionId);if(index==null||index<0)throw Error('기록이 바뀌었습니다. 다시 확인해 주세요');
        if(all){
          const copies=versions.filter((v,i)=>i!==index&&v.value!==null).map(v=>({...clone(v.value),id:'p'+crypto.randomUUID(),name:v.value.name+' (동시 수정본)'}));
          const added=C.capture(OD.state,{},copies,deviceId());OD.state=added.state;
        }
        OD.state=C.resolve(OD.state,pid,index,deviceId());OD.dirty=true;await applyCloud();await cache();
      });closeInfo();schedule(0);render();
    }catch(e){toast(e.message);}
  }
  function differs(versions){
    const parts=[['이름','name'],['소속','tag'],['생년월일시',p=>[p.cal,p.y,p.mo,p.d,p.h,p.min,p.noTime,p.gender]],['일반 메모','memo'],['연도 기록','yearMemos'],['강의 기록','studyNotes'],['GPT 풀이','aiReadings'],['관계','relations']];
    if(versions.some(v=>!v.value))return '한쪽 기기에서 이 명식을 삭제했습니다';
    const get=(p,k)=>C.stable((typeof k==='function'?k(p):p[k])??null),out=parts.filter(([,k])=>new Set(versions.map(v=>get(v.value,k))).size>1).map(([n])=>n);
    return out.length?'다른 곳: '+out.join(', '):'내용은 같고 표시만 다릅니다';
  }
  function conflictView(){
    const items=C.conflicts(OD.state);
    const text=p=>!p?'이 명식 삭제':p.name+' · '+p.y+'/'+p.mo+'/'+p.d+'\n\n일반 메모\n'+(p.memo||'')+'\n\n연도 기록\n'+(p.yearMemos||[]).map(n=>n.year+'년\n'+n.text).join('\n\n')+'\n\n강의 기록\n'+(p.studyNotes||[]).map(n=>(n.title||'제목 없음')+'\n'+n.text).join('\n\n')+'\n\nGPT 풀이\n'+Object.entries(p.aiReadings||{}).map(([y,n])=>y+'년\n'+n.text).join('\n\n');
    _openInfo('<h2>동시 수정 기록</h2>','<p class="section-hint">같은 명식을 두 기기에서 수정한 경우입니다. 선택하기 전까지 양쪽 기록을 보존합니다.</p>'+(items.map(({pid,versions})=>'<div class="card"><p class="section-hint" style="margin-top:0"><b>'+esc(differs(versions))+'</b></p>'+versions.map((v,i)=>'<details class="memo-review-item"><summary>기록 '+(i+1)+' · '+esc(v.value?.name||'삭제 기록')+(v.at?' · '+clock(v.at)+'에 저장':'')+(v.actor.split('_')[0]===deviceId()?' · 이 기기':'')+'</summary><div class="rd-text">'+esc(text(v.value))+'</div><button class="btn-primary" onclick="ugCloud.resolve('+esc(JSON.stringify(pid))+','+esc(JSON.stringify(v.actor+':'+v.seq))+',true)">이 기록 사용 · 다른 기록도 사본 보관</button></details>').join('')+'</div>').join('')||'<p>확인할 동시 수정 기록이 없습니다.</p>'));
  }
  function settingsHtml(){
    const id=configId(),now=phase(),signed=!!OD.account,main=(label,call)=>'<button class="btn-primary" onclick="ugCloud.'+call+'()">'+label+'</button>';
    return '<div class="card od-card"><div class="memo-heading">원드라이브 동기화</div><p class="od-line" data-od-status>'+esc(OD.message)+'</p>'
      +(now==='off'?'<p class="section-hint">한 번 연결하면 적을 때마다 저장하고, 앱을 열 때 다른 기기의 기록을 가져옵니다.</p>'+main('원드라이브 연결하기','login'):'')
      +(now==='other'?main('전에 쓰던 계정으로 로그인','previousAccount')+'<button class="btn-ghost" onclick="ugCloud.chooseAccount()">지금 계정으로 바꾸기</button><p class="section-hint">지금 로그인: '+esc(OD.account?.username||'')+' · 이 기기의 기록은 그대로 있습니다.</p>':'')
      +(now==='login'?'<p class="section-hint">이 기기의 기록은 그대로 있습니다. 한 번 누르면 이어집니다.</p>'+main('다시 연결','login'):'')
      +(now==='paused'?main('동기화 다시 켜기','unpause'):'')
      +(now==='conflict'?main('두 기기에서 고친 기록 확인','conflicts'):'')
      +(now==='wait'&&OD.ready&&remembered()?'<button class="btn-ghost" onclick="ugCloud.resume()">지금 다시 시도</button>':'')
      +(OD.active?(OD.otherKey?'<p class="section-hint">다른 기기에서 따로 시작한 기록이 있습니다. 모으면 두 쪽 기록이 모두 남습니다.</p>'+main('두 쪽 기록 모으기','addDevice')
          :store.get('ug_od_viakey',false)?'<p class="section-hint">다른 기기에서는 같은 Microsoft 계정으로 <b>원드라이브 연결하기</b>만 누르면 됩니다.</p>'
          :'<button class="btn-ghost" onclick="ugCloud.addDevice()">다른 기기 추가</button>')
        +'<button class="btn-ghost" onclick="ugCloud.sync()">지금 동기화</button>':'')
      +(!window.UNMYEONG_ONEDRIVE_CLIENT_ID?'<details '+(!id?'open':'')+'><summary>최초 앱 연결 설정'+(!id?' · 등록 필요':'')+'</summary><p class="section-hint">Microsoft 앱 등록은 한 번 필요합니다. 두 기기에 같은 앱 ID를 입력하세요. 비밀 키는 사용하지 않습니다.</p><input class="nb-title" id="od-client-id" aria-label="Microsoft 앱 ID" autocomplete="off" placeholder="애플리케이션(클라이언트) ID" value="'+esc(id)+'"><p><a href="onedrive-setup.html" target="_blank" rel="noopener">앱 등록 안내 보기 ↗</a></p></details>':'')
      +'<details class="od-more"><summary>연결 관리</summary>'
      +(signed?'<p class="section-hint">로그인: '+esc(OD.account.username||'Microsoft 계정')+'</p>':'')
      +'<p class="section-hint">명식, 메모, 저장한 풀이를 함께 씁니다. 녹음은 각 기기에 남습니다. 원드라이브에서는 운명공부 전용 폴더만 씁니다.</p>'
      +(OD.active?'<button class="btn-ghost" onclick="ugCloud.conflicts()">동시 수정 기록 확인</button><button class="btn-ghost" onclick="ugCloud.pause()">일시 정지</button>':'')
      +(OD.active&&!remembered()?'<button class="btn-ghost" onclick="ugCloud.remember()">이 기기에서 기억하기</button>':'')
      +(signed||remembered()?'<button class="btn-ghost" onclick="ugCloud.disconnect()">이 기기 연결 해제</button><p class="section-hint">연결을 해제해도 이 기기와 원드라이브의 기록은 남습니다.</p>':'')
      +(signed?'<details><summary>연결 코드로 잇기</summary><p class="section-hint">원드라이브에 연결 정보를 남기지 않는 방법입니다. 기기마다 코드를 한 번 입력합니다.</p>'
        +(OD.active&&OD.room?'<button class="btn-ghost" onclick="ugCloud.showCode()">이 기기의 연결 코드 보기</button>':'')
        +'<div class="pw-row" style="margin-top:12px"><input id="od-link-code" aria-label="연결 코드" autocomplete="off" autocapitalize="off" spellcheck="false" placeholder="예: ABCD-EFGH-JKMP"><button onclick="ugCloud.joinLink()">연결</button></div>'
        +'<button class="btn-ghost" onclick="ugCloud.createLink()">새 코드로 연결 만들기</button></details>':'')
      +(signed&&!OD.active?'<details><summary>예전 암호로 잇기</summary><div class="pw-row"><input id="od-pass" type="password" aria-label="동기화 암호" autocomplete="off" placeholder="예전에 정한 암호 · 8자 이상"><button onclick="ugCloud.start()">연결</button></div><label class="section-hint" style="display:flex;gap:8px;align-items:center;margin:12px 0"><input id="od-remember" type="checkbox" checked>이 기기에서 기억하기</label></details>':'')
      +'</details></div>';
  }
  function refreshSettings(){const e=document.getElementById('cloudSettings');if(e)e.innerHTML=settingsHtml();}
  window.ugCloud={createLink:()=>pair(true),joinLink:code=>pair(false,code),press,unpause,addDevice,startFresh,chooseAccount,previousAccount,switchAccount,phase,linked,lastSync:()=>Math.max(OD.last,store.get('ug_od_last',0)),showCode,login,start,pause,resolve,resume,remember:rememberCurrent,disconnect,conflicts:conflictView,sync:()=>{if(!OD.active){toast('원드라이브를 먼저 연결해 주세요');return;}return cycle();},settingsHtml,status:()=>OD.message,
    changed(){if(OD.applying)return;if(OD.active){OD.dirty=true;status('이 기기 저장됨 · 원드라이브 전송 대기');schedule(Math.min(2500,Math.max(0,8000-(Date.now()-OD.last))));}},
    badge(){const now=phase();return '<button class="save-status od-badge" data-phase="'+now+'" onclick="ugCloud.press()"><strong>원드라이브</strong><span data-od-status>'+esc(OD.message)+'</span><em data-od-act'+(ACT[now]?'':' hidden')+'>'+ACT[now]+'</em></button>';}
  };
  // 로그인하고 돌아온 뒤 하던 연결을 마저 한다. 잠금이 있으면 연 다음에 이어진다.
  async function carryOn(){
    if(tab.get('ug_od_intent')!=='1')return resume();
    if(settings.lock&&!sessionPw)return;
    if(!OD.account){tab.set('ug_od_intent',null);status('로그인을 마치지 않았습니다. 다시 눌러 주세요');return;}
    try{available();status('원드라이브에 연결하는 중');await settle();}catch(e){status(say(e));toast(OD.message);}finally{paint();}
  }
  const lock=document.getElementById('lockScreen');if(lock)new MutationObserver(()=>carryOn()).observe(lock,{attributes:true,attributeFilter:['class']});
  for(const type of ['pointerdown','keydown'])document.addEventListener(type,()=>{OD.touched=true;},{capture:true,passive:true});
  window.addEventListener('online',()=>{resume();schedule(0);});
  document.addEventListener('visibilitychange',()=>{
    if(document.visibilityState==='visible'){if(OD.hiddenAt&&Date.now()-OD.hiddenAt>30*60000)OD.touched=false;resume();schedule(0);return;}
    // 메모를 적고 바로 앱을 닫아도 보내지도록, 떠나는 순간 한 번 더 전송한다.
    OD.hiddenAt=Date.now();
    if(OD.active&&!OD.busy)Promise.resolve().then(()=>flushNotebook()).then(()=>cycle(true)).catch(()=>{});
  });
  document.addEventListener('focusout',()=>{if(OD.pending)schedule(0);});
  if(linked()&&remembered())OD.message='원드라이브 확인 중'+lastText();
  paint();
  if(validId(configId()))auth().then(()=>{OD.ready=true;status(linked()&&remembered()?paused()?'동기화 일시 정지'+lastText():OD.message:'한 번 연결하면 기기끼리 저절로 맞춰집니다');refreshSettings();return carryOn();}).catch(e=>{OD.ready=true;OD.need=linked();status(e.message);refreshSettings();});
  else{OD.ready=true;paint();}
})();
