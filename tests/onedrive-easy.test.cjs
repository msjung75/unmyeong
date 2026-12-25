// 새 연결 흐름 시험: 지어낸 기록, 흉내 낸 원드라이브
const test=require('node:test'),assert=require('node:assert/strict'),fs=require('fs'),{webcrypto:crypto}=require('crypto'),{JSDOM}=require('jsdom');
const C=require('../sync-core.js'),src=fs.readFileSync(__dirname+'/../onedrive.js','utf8');
const clone=x=>JSON.parse(JSON.stringify(x)),enc=x=>Buffer.from(x).toString('base64');
const key=async(p,s)=>crypto.subtle.importKey('raw',await crypto.subtle.digest('SHA-256',new TextEncoder().encode(p+s)),'AES-GCM',false,['encrypt','decrypt']);
const encrypt=async(d,p,s)=>{const iv=crypto.getRandomValues(new Uint8Array(12));return{iv:enc(iv),ct:enc(await crypto.subtle.encrypt({name:'AES-GCM',iv},await key(p,s),new TextEncoder().encode(JSON.stringify(d))))}};
const decrypt=async(d,p,s)=>JSON.parse(new TextDecoder().decode(await crypto.subtle.decrypt({name:'AES-GCM',iv:Buffer.from(d.iv,'base64')},await key(p,s),Buffer.from(d.ct,'base64'))));
const P=(id,memo,x={})=>({id,name:'가상'+id,y:1980,mo:1,d:1,memo,...x});
const settle=()=>new Promise(r=>setTimeout(r,60));
function cloud(o={}){const files=new Map();let n=0;const S={files,o,off:false,puts:0};
 S.files=files;S.fetch=async(url,q={})=>{if(S.off)throw new TypeError('Failed to fetch');const R=v=>({ok:true,status:200,json:async()=>clone(v),text:async()=>typeof v==='string'?v:JSON.stringify(v),headers:{get:()=>null}});
  if(url.includes('openid-configuration'))return R({});
  if(url.startsWith('https://dl.test/'))return R(files.get(url.split('/').at(-1)).body);
  if(url.endsWith('/special/approot'))return R({id:S.folder||'folder',parentReference:{driveId:S.drive||'drive'}});
  if(url.includes('/children')){const v=[...files.values()].map(f=>({id:f.id,name:f.name,eTag:f.eTag,size:f.body.length}));if(S.gate)await S.gate();return R({value:v})}
  if(q.method==='PUT'){const [,name,qs]=url.match(/:\/([^/]+):\/content(\?.*)?$/);let f=[...files.values()].find(f=>f.name===name);if(f&&/conflictBehavior=fail/.test(qs||'')&&!o.noFail)return{ok:false,status:409,headers:{get:()=>null}};if(o.noFail&&qs)if(o.noFail==='400')return{ok:false,status:400,headers:{get:()=>null}};if(!f)f={id:'f'+(++n),name,eTag:'0'};f.eTag=String(+f.eTag+1)+'x'+(++n);f.body=q.body;files.set(f.id,f);S.puts++;return R({id:f.id,eTag:f.eTag})}
  const id=url.match(/items\/([^?]+)/)[1];return R({id,eTag:files.get(id).eTag,'@microsoft.graph.downloadUrl':'https://dl.test/'+id})};return S}
class Need extends Error{}
// 기기 한 대: 저장소는 닫아도 남고, 로그인 상태를 바꿀 수 있다
function device(S,people=[],mode={}){const D={S,stored:new Map(),idb:new Map(),ss:new Map(),people:clone(people),mode:{signed:false,expired:false,frame:false,top:true,...mode},log:[]};
 D.open=async()=>{const dom=new JSDOM('<div data-od-status></div><textarea id="draft"></textarea>',{url:'https://example.test/u/'}),w=dom.window;D.w=w;
  Object.defineProperty(w,'crypto',{value:crypto});w.navigator.locks={request:async(n,f)=>f()};w.setTimeout=()=>1;w.clearTimeout=()=>{};w.fetch=(...a)=>D.S.fetch(...a);w.AbortSignal=AbortSignal;
  w.sessionStorage={getItem:k=>D.ss.has(k)?D.ss.get(k):null,setItem:(k,v)=>D.ss.set(k,String(v)),removeItem:k=>D.ss.delete(k)};
  Object.assign(w,{SajuSyncCore:C,UNMYEONG_ONEDRIVE_CLIENT_ID:'11111111-1111-1111-1111-111111111111',settings:{},sessionPw:null,currentId:'a',people:clone(D.people),store:{get:(k,d)=>D.stored.has(k)?clone(D.stored.get(k)):d,set:(k,v)=>D.stored.set(k,clone(v))},idbGet:async k=>D.idb.get(k),idbSet:async(k,v)=>{D.idb.set(k,structuredClone(v));return true},idbDel:async k=>{D.idb.delete(k);return true},TextEncoder,TextDecoder,b64:enc,encryptData:encrypt,decryptData:decrypt,esc:x=>String(x),render(){},view:'home',go(v){w.view=v},toast:x=>{D.toast=x},closeInfo(){D.info=null},_openInfo:(a,b)=>{D.info=a+b},flushNotebook:async()=>{},buildPayload:async()=>({people:clone(w.people)}),exportData:async()=>{D.exported=clone(w.people)},savePeople:async()=>{D.people=clone(w.people);D.stored.set('ug_people',clone(w.people));w.ugCloud?.changed();return true}});
  const acc={username:D.who||'one@example.test',homeAccountId:D.who||'h1'},M=D.mode;let resp=null;
  if(D.ss.get('_login')){const q=JSON.parse(D.ss.get('_login'));D.ss.delete('_login');if(q.prompt==='none'&&!M.top)resp='err';else if(M.cancel)resp='err';else{M.signed=true;M.expired=false;resp={account:acc}}}
  w.msal={InteractionRequiredAuthError:Need,PublicClientApplication:class{async initialize(){}async handleRedirectPromise(){if(resp==='err')throw new Need('login_required');return resp}getAllAccounts(){return M.signed?[acc]:[]}getActiveAccount(){return M.signed?acc:null}setActiveAccount(){}
   async acquireTokenSilent(r){D.log.push('token'+(r.cacheLookupPolicy||''));if(M.expired)throw new Need('x');return{accessToken:'t'}}async ssoSilent(){D.log.push('frame');if(!M.frame)throw new Need('blocked');M.expired=false;M.signed=true;return{account:acc,accessToken:'t'}}async loginRedirect(q){D.log.push('redirect'+(q.prompt?':'+q.prompt:''));D.ss.set('_login',JSON.stringify(q));D.left=true}async clearCache(){M.signed=false}}};
  D.left=false;w.eval(src);await settle();return D};
 D.press=async()=>{await D.w.ugCloud.press();await settle();if(D.left)await D.open()};
 D.sync=async()=>{await D.w.ugCloud.sync();await settle()};
 return D}
const memo=(D,id)=>D.w.people.find(p=>p.id===id)?.memo;
test('첫 기기 한 번, 두 번째 기기 한 번 누르면 이어지고 양쪽 기록이 모두 남는다',async()=>{const S=cloud(),a=device(S,[P('a','폰 메모')]),b=device(S,[P('b','패드 메모')]);
 await a.open();assert.equal(a.w.ugCloud.phase(),'off');await a.press();assert.equal(a.w.ugCloud.phase(),'on',a.w.ugCloud.status());assert.equal(a.w.view,'home');
 await b.open();await b.press();assert.equal(b.w.ugCloud.phase(),'on',b.w.ugCloud.status());assert.equal(memo(b,'a'),'폰 메모');await a.sync();assert.equal(memo(a,'b'),'패드 메모');
 assert.equal([...S.files.values()].filter(f=>f.name==='unmyeong-key.json').length,1);
 for(const f of S.files.values())assert.ok(!f.body.includes('폰 메모')&&!f.body.includes('가상'));
 // 다시 열면 누르지 않아도 이어진다
 a.w.people.find(p=>p.id==='a').memo='고침';await a.w.savePeople();await a.sync();await b.open();assert.equal(b.w.ugCloud.phase(),'on');assert.equal(memo(b,'a'),'고침')});
for(const noFail of [false,'replace','400'])test('두 기기가 동시에 처음 연결해도 한 묶음으로 모인다 '+noFail,async()=>{const S=cloud({noFail}),a=device(S,[P('a','1')],{signed:true}),b=device(S,[P('b','2')],{signed:true});
 await a.open();await b.open();let k=0,go;const both=new Promise(r=>go=r);S.gate=async()=>{if(++k===2)go();if(k<=2)await both};
 await Promise.all([a.press(),b.press()]);S.gate=null;for(let i=0;i<4;i++){await a.sync();await b.sync()}
 assert.equal(a.w.people.length,2,a.w.ugCloud.status());assert.equal(b.w.people.length,2,b.w.ugCloud.status());assert.equal(a.stored.get('ug_od_room'),b.stored.get('ug_od_room'))});
test('하루가 지나 로그인이 끝나면 누르지 않아도 다시 이어진다',async()=>{const S=cloud(),a=device(S,[P('a','1')]);await a.open();await a.press();a.mode.expired=true;a.log.length=0;await a.open();assert.ok(a.log.includes('redirect:none'),a.log.join());assert.ok(a.left);await a.open();assert.equal(a.w.ugCloud.phase(),'on');assert.equal(a.stored.get('ug_od_frame'),'no');
 // 다음 날은 숨은 창을 기다리지 않는다
 a.stored.set('ug_od_auto_at',0);a.mode.expired=true;a.log.length=0;await a.open();assert.ok(!a.log.includes('frame'));assert.ok(a.log.includes('redirect:none'));await a.open();assert.equal(a.w.ugCloud.phase(),'on')});
test('저절로 안 되면 되풀이하지 않고 한 번 누르면 이어진다',async()=>{const S=cloud(),a=device(S,[P('a','1')],{});await a.open();await a.press();a.mode.expired=true;a.mode.top=false;await a.open();assert.ok(a.left);a.log.length=0;await a.open();assert.ok(!a.left);assert.equal(a.w.ugCloud.phase(),'login');assert.match(a.w.ugCloud.status(),/마지막 동기화/);
 a.log.length=0;await a.open();assert.ok(!a.log.some(x=>x.startsWith('redirect')),'다시 열어도 자동으로 되풀이하지 않는다');await a.press();assert.equal(a.w.ugCloud.phase(),'on',a.w.ugCloud.status());assert.equal(memo(a,'a'),'1')});
test('이미 화면을 눌렀거나 인터넷이 안 되면 화면을 떠나지 않는다',async()=>{const S=cloud(),a=device(S,[P('a','1')]);await a.open();await a.press();a.mode.expired=true;S.off=true;await a.open();assert.ok(!a.left);S.off=false;
 a.w.document.fire('pointerdown');await a.w.ugCloud.resume();await settle();assert.ok(!a.left);assert.equal(a.w.ugCloud.phase(),'login')});
test('예전 코드로 이어진 기기는 그대로 이어지고, 허락하면 새 기기가 코드 없이 붙는다',async()=>{const S=cloud(),a=device(S,[P('a','옛 기록')],{signed:true});await a.open();await a.w.ugCloud.createLink();await settle();const room=a.stored.get('ug_od_room');await a.open();assert.equal(a.w.ugCloud.phase(),'on');assert.equal(a.stored.get('ug_od_room'),room);assert.ok(![...S.files.values()].some(f=>f.name.includes('key')),'묻지 않고 연결 정보를 올리지 않는다');
 const b=device(S,[P('b','새 기기')]);await b.open();await b.press();assert.match(b.info,/이미 쓰는 기기/);assert.notEqual(b.w.ugCloud.phase(),'on');assert.equal(memo(b,'b'),'새 기기');
 await a.w.ugCloud.addDevice();await settle();assert.equal(a.stored.get('ug_od_room'),room);await b.press();assert.equal(b.w.ugCloud.phase(),'on',b.w.ugCloud.status());assert.equal(memo(b,'a'),'옛 기록');await a.sync();assert.equal(memo(a,'b'),'새 기기')});
test('직접 정한 옛 암호는 원드라이브에 적지 않고, 옛 기기도 기록을 잃지 않고 모인다',async()=>{const S=cloud(),mk=async D=>{await D.open();const e=D.w.document.createElement('input');e.id='od-pass';e.value='my-own-password';const c=D.w.document.createElement('input');c.id='od-remember';c.checked=true;D.w.document.body.append(e,c);await D.w.ugCloud.start();await settle()};
 const a=device(S,[P('a','폰')],{signed:true}),b=device(S,[P('b','패드')],{signed:true});await mk(a);await mk(b);await a.sync();assert.equal(a.w.people.length,2);
 await a.w.ugCloud.addDevice();await settle();assert.ok(![...S.files.values()].some(f=>f.body.includes('my-own-password')));
 b.w.people.find(p=>p.id==='b').memo='패드에서 더 적음';await b.w.savePeople();await b.sync();assert.equal(b.w.ugCloud.phase(),'on');assert.match(b.w.ugCloud.settingsHtml(),/두 쪽 기록 모으기/);
 await b.w.ugCloud.addDevice();await settle();await a.sync();assert.equal(a.stored.get('ug_od_room'),b.stored.get('ug_od_room'));
 assert.equal(a.w.ugCloud.phase(),'conflict');const all=JSON.stringify([a.w.people,b.w.people]);assert.ok(all.includes('패드에서 더 적음')&&all.includes('폰'))});
test('오프라인에서 두 기기가 같은 사람을 고치면 둘 다 남고 고른 뒤에도 사본이 남는다',async()=>{const S=cloud(),a=device(S,[P('a','처음')]),b=device(S);await a.open();await a.press();await b.open();await b.press();S.off=true;a.w.people[0].memo='폰 수정';await a.w.savePeople();await a.sync();b.w.people[0].memo='패드 수정';await b.w.savePeople();await b.sync();assert.match(a.w.ugCloud.status(),/인터넷|오프라인/);S.off=false;await a.sync();await b.sync();await a.sync();
 assert.equal(a.w.ugCloud.phase(),'conflict');assert.equal(memo(a,'a'),'폰 수정');assert.equal(memo(b,'a'),'패드 수정');await a.press();assert.match(a.info,/다른 곳: 일반 메모/);const call=a.info.match(/ugCloud\.resolve\(("[^"]+"),("[^"]+"),true\)/);await a.w.ugCloud.resolve(JSON.parse(call[1]),JSON.parse(call[2]),true);await a.sync();await b.sync();await a.sync();
 for(const D of [a,b]){const m=D.w.people.map(p=>p.memo).sort();assert.deepEqual([...m],['패드 수정','폰 수정'].sort());assert.equal(D.w.ugCloud.phase(),'on')}});
test('적고 바로 화면을 떠나도 보내고, 연결을 풀었다 다시 눌러도 이어진다',async()=>{const S=cloud(),a=device(S,[P('a','처음')]);await a.open();await a.press();a.w.people[0].memo='닫기 직전';await a.w.savePeople();const n=S.puts;a.w.document.visibilityState='hidden';a.w.document.fire('visibilitychange');await settle();assert.equal(S.puts,n+1);
 a.w.document.visibilityState='visible';await a.w.ugCloud.disconnect();assert.equal(a.w.ugCloud.phase(),'off');assert.equal(memo(a,'a'),'닫기 직전');await a.press();assert.equal(a.w.ugCloud.phase(),'on',a.w.ugCloud.status());
 await a.w.ugCloud.pause();assert.equal(a.w.ugCloud.phase(),'paused');await a.open();assert.equal(a.w.ugCloud.phase(),'paused');await a.press();assert.equal(a.w.ugCloud.phase(),'on')});
test('로그인을 취소하면 기록은 그대로이고 다시 누를 수 있다',async()=>{const S=cloud(),a=device(S,[P('a','1')],{cancel:true});await a.open();await a.press();assert.equal(a.w.ugCloud.phase(),'off');assert.equal(memo(a,'a'),'1');a.mode.cancel=false;await a.press();assert.equal(a.w.ugCloud.phase(),'on')});
test('잠금이 걸린 앱은 연 다음에 이어진다',async()=>{const S=cloud(),a=device(S,[P('a','1')]);await a.open();a.w.settings.lock={};a.w.sessionPw='x';await a.press();/* 다시 열렸고 잠금 없음으로 흉내 */assert.equal(a.w.ugCloud.phase(),'on')});

const files=S=>JSON.stringify([...S.files.values()].map(f=>[f.name,f.body]));
test('Microsoft가 드라이브 번호를 대소문자나 앞자리 0만 다르게 줘도 같은 계정으로 본다',async()=>{const S=cloud();S.drive='0CE6D72';S.folder='0CE6D72!s1';const a=device(S,[P('a','1')]);await a.open();await a.press();S.drive='ce6d72';S.folder='ce6d72!s1';await a.open();assert.equal(a.w.ugCloud.phase(),'on',a.w.ugCloud.status());assert.equal(memo(a,'a'),'1')});
test('같은 계정에서 전용 폴더가 지워졌다 새로 생기면 저절로 이어지고 기록과 삭제가 그대로다',async()=>{const S=cloud(),a=device(S,[P('a','폰'),P('x','지울 사람')],{signed:true}),b=device(S,[P('b','패드')],{signed:true});await a.open();await a.w.ugCloud.createLink();await settle();const code=a.info.match(/[2-9A-Z]{4}(?:-[2-9A-Z]{4}){2}/)[0];await b.open();await b.w.ugCloud.joinLink(code);await settle();await a.sync();await b.sync();
 a.w.people=a.w.people.filter(p=>p.id!=='x');await a.w.savePeople();await a.sync();await b.sync();assert.ok(!b.w.people.some(p=>p.id==='x'));const room=a.stored.get('ug_od_room');
 S.files.clear();S.folder='folder-new';a.w.people.find(p=>p.id==='a').memo='끊긴 동안 폰';await a.w.savePeople();
 await a.open();assert.equal(a.w.ugCloud.phase(),'on',a.w.ugCloud.status());assert.equal(a.stored.get('ug_od_room'),room);assert.equal(memo(a,'a'),'끊긴 동안 폰');
 await b.open();assert.equal(b.w.ugCloud.phase(),'on',b.w.ugCloud.status());await a.sync();await b.sync();for(const D of [a,b]){assert.equal(memo(D,'a'),'끊긴 동안 폰');assert.equal(memo(D,'b'),'패드');assert.ok(!D.w.people.some(p=>p.id==='x'),'지운 사람이 되살아나지 않는다');assert.equal(D.w.ugCloud.phase(),'on')}});
test('폴더가 새로 생긴 뒤 연결 해제를 하고 다시 눌러도 같은 계정이면 이어진다',async()=>{const S=cloud(),a=device(S,[P('a','1')]);await a.open();await a.press();S.files.clear();S.folder='f2';await a.w.ugCloud.disconnect();a.log.length=0;await a.press();assert.ok(a.log.includes('redirect:select_account'),a.log.join());assert.equal(a.w.ugCloud.phase(),'on',a.w.ugCloud.status());assert.equal(memo(a,'a'),'1')});
test('다른 계정이면 아무것도 올리지 않고 고르게 하며, 바꾸면 사본을 먼저 남기고 기록이 모두 옮겨지고, 되돌아올 수도 있다',async()=>{const S=cloud(),T=cloud();T.drive='other';T.folder='tf';const a=device(S,[P('a','내 기록')],{signed:true});await a.open();await a.w.ugCloud.createLink();await settle();const old=files(S),people=JSON.stringify(a.w.people);
 a.S=T;a.who='two@example.test';await a.open();assert.equal(a.w.ugCloud.phase(),'login');await a.press();assert.equal(a.w.ugCloud.phase(),'other',a.w.ugCloud.status());assert.equal(T.files.size,0);assert.equal(JSON.stringify(a.w.people),people);assert.match(a.w.ugCloud.settingsHtml(),/전에 쓰던 계정으로 로그인/);await a.press();assert.match(a.info,/two@example\.test/);assert.equal(T.files.size,0);
 T.off=true;await a.w.ugCloud.switchAccount();await settle();assert.equal(JSON.stringify(a.w.people),people);assert.notEqual(a.w.ugCloud.phase(),'on');T.off=false;await a.open();assert.equal(a.w.ugCloud.phase(),'other');
 await a.w.ugCloud.switchAccount();await settle();assert.equal(a.w.ugCloud.phase(),'on',a.w.ugCloud.status());assert.equal(a.exported.length,1);assert.equal(a.idb.get('onedrive-before-switch').payload.people.length,1);assert.equal(files(S),old,'옛 계정 파일은 그대로');assert.equal(memo(a,'a'),'내 기록');await a.open();assert.equal(a.w.ugCloud.phase(),'on');
 a.w.people[0].memo='새 계정에서 고침';await a.w.savePeople();await a.sync();
 a.S=S;a.who='';await a.open();await a.press();assert.equal(a.w.ugCloud.phase(),'other',a.w.ugCloud.status());await a.w.ugCloud.switchAccount();await settle();assert.equal(a.w.ugCloud.phase(),'on',a.w.ugCloud.status());const all=JSON.stringify([...a.w.people]);assert.ok(all.includes('새 계정에서 고침'))});
test('예전 계정으로 로그인을 고르면 계정 고르는 화면이 열리고 그대로 이어진다',async()=>{const S=cloud(),T=cloud();T.drive='other';const a=device(S,[P('a','1')]);await a.open();await a.press();a.S=T;a.who='two@example.test';await a.open();await a.press();assert.equal(a.w.ugCloud.phase(),'other');a.log.length=0;await a.w.ugCloud.previousAccount();await settle();assert.ok(a.left);assert.ok(a.log.includes('redirect:select_account'));a.S=S;a.who='';await a.open();assert.equal(a.w.ugCloud.phase(),'on',a.w.ugCloud.status());assert.equal(T.files.size,0)});
