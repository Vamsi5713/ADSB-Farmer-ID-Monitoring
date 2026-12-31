// ADSB Farmer ID Monitoring - Google Apps Script backend. Separate project; does not use Tier-2 data.
// One main spreadsheet (counts, contacts, logins) + one spreadsheet per district.
// Do not put this file in a public repository. No phone numbers or keys belong in it: they go in Script properties.
const ADMINS='9550698843,9515851214'; // admin mobile numbers, comma separated, e.g. '98XXXXXXXX,95XXXXXXXX'
const INIT='Farmer ID Initiated',NONOWNER='Non-Landowner',TZ='Asia/Kolkata',MAX_LIST=15000;
const AREA=['d','m','v','total','reg','appr','pend','rej','chk','init','non','conf','last','start','cnt','tM','tA','tP','tR','tN','tD','tC','dates','draft']; // draft is a part of pend
const CONTACT=['d','m','v','mobile','role'];
const FARMER=['key','m','v','name','phone','aad4','st'];   // farmers without approved ID. st: P not registered, D application in draft (not submitted), both are pending; A approval pending, R rejected, C check again
const FEED=['key','m','v','st','status','enrollment','date','remarks','mobile','time']; // st also G approved, X not in the latest report
const TRACK=['key','res','fid','fname','eid'];                 // res: A approved, P approval pending, R rejected, N no ID found, D same ID given for several farmers, C could not be checked
const PINS=['mobile','salt','hash','time'],DIST=['d','id','imported','farmers'],LOG=['time','mobile','action','details'];
const MAIN={Contacts:CONTACT,Admin_PINs:PINS,Districts:DIST,Activity_Log:LOG};
const KEYRE=/^F[\w-]{16}$/,ENROLL=/^(\d{2})[\s_\-.\/]*(\d{3})[\s_\-.\/]*(\d{4})[\s_\-.\/]*(\d{6})[\s_\-.\/]*(\d{6})$/;

// ---------- run from the editor by the owner ----------
function ownerOnly_(){const a=Session.getActiveUser().getEmail(),o=Session.getEffectiveUser().getEmail();if(!a||a!==o)throw Error('Owner only')}
// First write the admin numbers in the ADMINS line above, then run this. The admin PIN appears in the execution log.
function setup(){
  ownerOnly_();const p=props_();if(!admins_().length)throw Error('Write the admin numbers in the ADMINS line at the top of Code.gs first');
  const id=p.getProperty('DB_ID'),ss=id?SpreadsheetApp.openById(id):SpreadsheetApp.create('ADSB Farmer ID Monitoring - Main');
  p.setProperty('DB_ID',ss.getId());for(const n in MAIN)tab_(ss,n,MAIN[n]);
  for(const k of ['PIN_SECRET','TOKEN_SECRET'])if(!p.getProperty(k))p.setProperty(k,Utilities.getUuid()+Utilities.getUuid());
  // counts written by the first version, one row per village
  const o=ss.getSheetByName('Areas');if(o){MAIN_=ss;const by=new Map(),h=o.getRange(1,1,1,Math.max(1,o.getLastColumn())).getDisplayValues()[0];if(o.getLastRow()>1)read_(ss,'Areas',h).forEach(a=>{if(!by.has(a.d))by.set(a.d,[]);by.get(a.d).push(a)});lock_(()=>by.forEach((rows,d)=>writeAreas_(d,rows)));ss.deleteSheet(o);bump_()}
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='tick').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('tick').timeBased().everyMinutes(30).create();
  lock_(()=>newPins_(admins_().map(mobile=>({mobile})))).forEach(x=>Logger.log('Admin '+x.mobile+' PIN: '+x.pin));
  Logger.log('Main spreadsheet: '+ss.getUrl());
}
// Forgotten admin PIN: run this, then read the new PINs in the execution log.
function resetAdminPins(){ownerOnly_();lock_(()=>savePins_(admins_().map(mobile=>({mobile,pin:newPin_()})))).forEach(x=>{cache_().remove('fail:'+x.mobile);Logger.log('Admin '+x.mobile+' PIN: '+x.pin)})}
// Only if the secret key file is lost for good: the next upload starts with a new key and earlier remarks no longer match.
function forgetKey(){ownerOnly_();props_().deleteProperty('KEY_CHECK')}

// ---------- helpers ----------
function props_(){return PropertiesService.getScriptProperties()}
function cache_(){return CacheService.getScriptCache()}
let MAIN_=null;
function main_(){if(MAIN_)return MAIN_;const id=props_().getProperty('DB_ID');if(!id)throw Error('Run setup first');return MAIN_=SpreadsheetApp.openById(id)}
function tab_(ss,n,h){let s=ss.getSheetByName(n);if(s)return s;s=ss.insertSheet(n);fit_(s,h.length);s.getRange(1,1,1,h.length).setValues([h]);s.setFrozenRows(1);return s}
function fit_(s,n){const c=s.getMaxColumns();if(c>n)s.deleteColumns(n+1,c-n)}
function read_(ss,n,h,from){const s=ss.getSheetByName(n),a=from||2,c=s?s.getLastRow()-a+1:0;return c<1?[]:s.getRange(a,1,c,h.length).getDisplayValues().map(r=>obj_(h,r))}
function obj_(h,r){return Object.fromEntries(h.map((k,i)=>[k,typeof r[i]==='string'?r[i].replace(/^'/,''):r[i]]))}
function clean_(v){const s=String(v??'');return /^[=+\-@]/.test(s)?"'"+s:s}
function write_(s,h,rows,at){for(let i=0;i<rows.length;i+=10000){const p=rows.slice(i,i+10000),r0=at+i,end=r0+p.length-1;if(s.getMaxRows()<end)s.insertRowsAfter(s.getMaxRows(),end-s.getMaxRows());const g=s.getRange(r0,1,p.length,h.length);g.setNumberFormat('@');g.setValues(p.map(o=>h.map(k=>clean_(o[k]))))}}
function replace_(s,h,rows){const n=s.getLastRow()-1;write_(s,h,rows,2);if(n>rows.length)s.getRange(rows.length+2,1,n-rows.length,h.length).clearContent()}
function lock_(fn){const l=LockService.getScriptLock();l.waitLock(30000);try{return fn()}finally{SpreadsheetApp.flush();l.releaseLock()}}
function norm_(v){return String(v??'').trim().toLowerCase().replace(/[^\p{L}\p{N}]/gu,'')}
function dist_(v){const n=norm_(v);return n==='ysr'?'ysrkadapa':n}
function vname_(v){return norm_(String(v).replace(/\s*\[[^\]]*\]\s*$/,''))}   // "Kothapalli [1506077]" -> kothapalli
function loc_(a){return [dist_(a.d),norm_(a.m),norm_(a.v)].join('|')}
function day_(t){return Utilities.formatDate(new Date(t),TZ,'yyyy-MM-dd')}
function audit_(m,a,d){try{main_().getSheetByName('Activity_Log').appendRow([new Date().toISOString(),m,a,d].map(clean_))}catch(e){}}
function zip_(o){return Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(o))).getBytes())}
function unzip_(b){return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b),'application/gzip')).getDataAsString('UTF-8'))}
function cput_(k,b,ttl){try{const n=Math.ceil(b.length/90000),m={};for(let i=0;i<n;i++)m[k+':'+i]=b.slice(i*90000,(i+1)*90000);m[k+':n']=String(n);cache_().putAll(m,ttl||21600)}catch(e){}}
function cget_(k){const n=Number(cache_().get(k+':n')||0);if(!n)return null;const ks=[...Array(n).keys()].map(i=>k+':'+i),m=cache_().getAll(ks);let s='';for(const x of ks){if(!m[x])return null;s+=m[x]}return s}
function ver_(){return props_().getProperty('VER')||'0'}
function bump_(){props_().setProperty('VER',String(Date.now()))}
// Village counts: one column per district in the tab AreaData, packed as text, so an update writes a few cells instead of every village row.
function areaCols_(){const s=tab_(main_(),'AreaData',['-']),h=s.getRange(1,1,1,Math.max(1,s.getLastColumn())).getDisplayValues()[0];return {s,h}}
function unpackCol_(d,cells){const j=cells.map(x=>x.slice(1)).join('');return j?JSON.parse(j).map(r=>obj_(AREA,[d,...r])):[]}
function readAreas_(only){
  const {s,h}=areaCols_(),n=s.getLastRow()-1;if(n<1)return [];
  if(only!==undefined){const c=h.indexOf(only);return c<0?[]:unpackCol_(only,s.getRange(2,c+1,n,1).getDisplayValues().map(r=>r[0]))}
  const v=s.getRange(2,1,n,h.length).getDisplayValues();return h.flatMap((d,c)=>d==='-'?[]:unpackCol_(d,v.map(r=>r[c]))).sort((x,y)=>x.d<y.d?-1:x.d>y.d?1:0);
}
function writeAreas_(d,rows){ // call inside lock_
  const {s,h}=areaCols_();let c=h.indexOf(d);if(c<0){c=h.length;if(s.getMaxColumns()<=c)s.insertColumnsAfter(s.getMaxColumns(),1);s.getRange(1,c+1,1,1).setValues([[d]])}
  const j=JSON.stringify(rows.map(a=>AREA.slice(1).map(k=>k==='m'||k==='v'||k==='last'||k==='dates'?String(a[k]??''):Number(a[k]||0)))),out=[];if(rows.length)for(let i=0;i<j.length;i+=CELL)out.push(['z'+j.slice(i,i+CELL)]);
  const old=s.getLastRow()-1,n=Math.max(old,out.length);if(!n)return;if(s.getMaxRows()<n+1)s.insertRowsAfter(s.getMaxRows(),n+1-s.getMaxRows());while(out.length<n)out.push(['']);s.getRange(2,c+1,n,1).setValues(out);
}
function areasZ_(){const k='areas:'+ver_();let b=cget_(k);if(!b){b=zip_(readAreas_().map(a=>AREA.map(c=>a[c])));cput_(k,b)}return b}
function areas_(){return unzip_(areasZ_()).map(r=>obj_(AREA,r))}
function contacts_(){const k='ct:'+ver_();let b=cget_(k);if(!b){b=zip_(read_(main_(),'Contacts',CONTACT));cput_(k,b)}return unzip_(b)}
function districtSs_(d){const r=read_(main_(),'Districts',DIST).find(x=>x.d===d);if(!r)throw Error('District not loaded: '+d);return SpreadsheetApp.openById(r.id)}

// ---------- login ----------
function admins_(){return String(ADMINS||props_().getProperty('ADMIN_MOBILES')||'').split(/[\s,]+/).filter(x=>/^\d{10}$/.test(x))}
function newPin_(){return String(parseInt(Utilities.getUuid().replace(/-/g,'').slice(0,12),16)%1000000).padStart(6,'0')}
function hmac_(t,k){const s=props_().getProperty(k);if(!s)throw Error('Login is not set up yet');return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(t,s))}
function savePins_(list){
  const s=main_().getSheetByName('Admin_PINs'),now=new Date().toISOString(),rows=list.map(c=>{const salt=Utilities.getUuid();return {mobile:c.mobile,salt,hash:hmac_(c.mobile+':'+salt+':'+c.pin,'PIN_SECRET'),time:now}});
  const at=new Map(read_(main_(),'Admin_PINs',PINS).map((r,i)=>[r.mobile,i+2])),add=[];rows.forEach(r=>at.has(r.mobile)?write_(s,PINS,[r],at.get(r.mobile)):add.push(r));write_(s,PINS,add,s.getLastRow()+1);return list;
}
// Numbers that already have a PIN keep it. Returns only the new ones.
function newPins_(list){const have=new Set(read_(main_(),'Admin_PINs',PINS).map(r=>r.mobile)),u=new Map();list.forEach(c=>{if(!have.has(c.mobile)&&!u.has(c.mobile))u.set(c.mobile,{...c,pin:newPin_()})});return savePins_([...u.values()])}
function rskAreas_(c,areas){
  const local=areas.filter(a=>dist_(a.d)===dist_(c.d)&&norm_(a.m)===norm_(c.m)),n=norm_(c.v),base=n.replace(/\d+$/,'');
  const exact=local.filter(a=>vname_(a.v)===n);return exact.length?exact:base&&base!==n?local.filter(a=>vname_(a.v)===base):[];
}
// MAO: whole mandal. RSK/VAA: matching village. DAO/ADA numbers get no farmer access (same as Tier-2).
function assigned_(mobile){
  const cs=contacts_().filter(c=>c.mobile===mobile&&!/^(dao|ada)$/i.test(c.role));if(!cs.length)return [];const areas=areas_(),out=new Map();
  for(const c of cs)(/^mao$/i.test(c.role)?areas.filter(a=>dist_(a.d)===dist_(c.d)&&norm_(a.m)===norm_(c.m)):rskAreas_(c,areas)).forEach(a=>out.set(loc_(a),[a.d,a.m,a.v]));
  return [...out.values()];
}
// Officers log in with the registered mobile number only. Admin numbers also need the PIN from setup.
function loginMobile(mobile,pin){
  mobile=String(mobile||'').trim();pin=String(pin||'').trim();if(!/^\d{10}$/.test(mobile))throw Error('Enter a 10 digit mobile number');
  if(admins_().includes(mobile)){
    if(!pin)return {needPin:true};
    const k='fail:'+mobile,c=cache_(),bad='Wrong PIN',l=LockService.getScriptLock();l.waitLock(20000);try{const n=Number(c.get(k)||0);if(n>=5)throw Error('Too many wrong attempts; try again after 30 minutes');c.put(k,String(n+1),1800)}finally{l.releaseLock()}
    const r=read_(main_(),'Admin_PINs',PINS).find(x=>x.mobile===mobile);if(!r||hmac_(mobile+':'+r.salt+':'+pin,'PIN_SECRET')!==r.hash){audit_(mobile,'login failed','');throw Error(bad)}c.remove(k);
  }
  const s=who_(mobile);if(!s.admin&&!s.areas.length)throw Error(contacts_().some(c=>c.mobile===mobile)?'No village is mapped to this number; contact your MAO':'Number not in the officer contacts');
  audit_(mobile,'login','');const t=mobile+'.'+(Date.now()+12*3600e3);return {...s,token:t+'.'+hmac_(t,'TOKEN_SECRET')};
}
function who_(m){const admin=admins_().includes(m);return admin?{mobile:m,admin,areas:[],keyCheck:props_().getProperty('KEY_CHECK')||''}:{mobile:m,admin,areas:assigned_(m),role:contacts_().some(c=>c.mobile===m&&c.role==='MAO')?'MAO':'RSK'}}
function auth_(token,admin){const p=String(token||'').split('.');if(p.length!==3||!(Number(p[1])>Date.now())||hmac_(p[0]+'.'+p[1],'TOKEN_SECRET')!==p[2])throw Error('Login expired; login again');const s=who_(p[0]);if(admin?!s.admin:!s.admin&&!s.areas.length)throw Error('Access denied');return s}
function resumeSession(token){return {...auth_(token),token}}

// ---------- counts (public: numbers only) ----------
function overview(known){const v=ver_(),p=props_(),o={ver:v,trackOn:p.getProperty('TRACK_ON')||'',asOn:p.getProperty('AS_ON')||''};return known===v?{...o,same:true}:{...o,keys:AREA,z:areasZ_()}}

// ---------- farmer list and feedback ----------
// The feedback sheet is a log: the newest row of a farmer counts. Only rows added since the last read are fetched.
function latest_(ss,d){
  const s=ss.getSheetByName('Feedback'),k='fb:'+ver_()+':'+norm_(d),n=s.getLastRow(),b=cget_(k),c=b?unzip_(b):{n:1,m:{}};if(c.n>n){c.n=1;c.m={}}
  if(n>c.n){read_(ss,'Feedback',FEED,c.n+1).forEach(f=>{c.m[f.key]=f});c.n=n;cput_(k,zip_(c))}return c.m;
}
// Public (no login): mobile and Aadhaar masked, entered IDs hidden. Officers: full mobile. Aadhaar is never stored here beyond its last 4 digits.
function farmers(token,d,m,v){
  const pub=!token,a=pub?{admin:true,areas:[]}:auth_(token),ok=new Set(a.areas.map(x=>x.join('|')));if(!d||!m)throw Error('Select district and mandal');
  const list=areas_().filter(x=>x.d===d&&x.m===m&&(!v||x.v===v)&&x.cnt&&(a.admin||ok.has([x.d,x.m,x.v].join('|'))));
  if(!list.length)return {rows:[]};if(list.reduce((n,x)=>n+x.cnt,0)>MAX_LIST)throw Error('Select a village; this mandal is too large');
  const ss=districtSs_(d),s=ss.getSheetByName('Farmers'),fb=latest_(ss,d),tr=track_(ss),from=Math.min(...list.map(x=>x.start)),to=Math.max(...list.map(x=>x.start+x.cnt)),want=new Set(list.map(x=>x.m+'|'+x.v));
  const rows=s.getRange(from,1,to-from,FARMER.length).getDisplayValues().filter(r=>want.has(r[1]+'|'+r[2])).map(r=>view_(r,fb,tr,pub));
  return {keys:[...FARMER,'status','enrollment','date','remarks','time','track'],rows};
}
// key,m,v,name,phone,aad4,st,status,enrollment,date,remarks,time,track
function view_(r,fb,tr,pub){
  const f=fb[r[0]],t=tr[r[0]],o=[...r,...(f?[f.status,f.enrollment,f.date,f.remarks,f.time]:['','','','','']),f&&t&&t.eid===f.enrollment?t.res:''];
  if(pub){o[0]='';o[4]=o[4]?'XXXXXX'+o[4].slice(-4):'';o[8]='';o[10]=o[10].replace(/\d[\d\s_\-.]{4,}\d/g,x=>'X'.repeat(x.length))}return o;
}
// Farmer list behind the cards, one district at a time. size 0 = all rows (download). sel: chosen areas [[d,m,v]]
function statusList(token,status,d,m,v,q,page,size,sel,sk,sd){
  const pub=!token,a=pub?{admin:true,areas:[]}:auth_(token);if(!d)throw Error('Select a district');
  const pend=o=>'PD'.includes(o[6]),T={draft:o=>o[6]==='D',all:()=>true,pend,none:o=>pend(o)&&!o[7],[INIT]:o=>pend(o)&&o[7]===INIT,[NONOWNER]:o=>pend(o)&&o[7]===NONOWNER,updated:o=>pend(o)&&!!o[7],approval:o=>o[6]==='A',rejected:o=>o[6]==='R',check:o=>o[6]==='C',notfound:o=>pend(o)&&(o[12]==='N'||o[12]==='D')}[status];if(!T)throw Error('Invalid status');
  const S=(Array.isArray(sel)?sel:[]).filter(x=>x[0]===d),any=Array.isArray(sel)&&sel.length,mine=new Set(a.areas.filter(x=>x[0]===d).map(x=>x[1]+'|'+x[2])),nq=norm_(q);
  const okArea=r=>(!m||r[1]===m)&&(!v||r[2]===v)&&(a.admin||mine.has(r[1]+'|'+r[2]))&&(!any||S.some(x=>x[1]===r[1]&&(!x[2]||x[2]===r[2])));
  const ss=districtSs_(d),s=ss.getSheetByName('Farmers'),n=s.getLastRow()-1;if(n<1)return {total:0,rows:[]};const fb=latest_(ss,d),tr=track_(ss);
  const out=s.getRange(2,1,n,FARMER.length).getDisplayValues().filter(okArea).map(r=>view_(r,fb,tr,pub)).filter(o=>T(o)&&(!nq||norm_(o[3]+o[4]+o[2]+o[5]+o[8]).includes(nq)));
  const col={m:1,v:2,name:3,phone:4,id:5,approval:6,status:7,fid:8,remarks:10,time:11}[sk];if(col)out.sort((x,y)=>String(x[col]).localeCompare(String(y[col]))*(Number(sd)<0?-1:1));
  const z=Number(size)||0,p=Math.max(0,Number(page)||0);return {total:out.length,rows:z?out.slice(p*z,p*z+z):out};
}
function getActivity(token){auth_(token,true);const n=main_().getSheetByName('Activity_Log').getLastRow();return read_(main_(),'Activity_Log',LOG,Math.max(2,n-4999))}
function track_(ss){return Object.fromEntries(read_(ss,'Tracking',TRACK).map(t=>[t.key,t]))}
// Farmer ID (11 digits) or Enrollment ID (2-3-4-6-6 digits, any separator), in one standard form so the portal check can read it
function idText_(v){v=String(v||'').trim();if(/^\d{11}$/.test(v))return v;const m=v.match(ENROLL);if(m)return m.slice(1).join('_');throw Error('Enter an 11 digit Farmer ID, or an Enrollment ID like 28_502_5324_594984_006038')}
function saveFeedback(token,d,key,f){
  const a=auth_(token);f=f||{};if(![INIT,NONOWNER].includes(f.status))throw Error('Select a status');
  const eid=f.status===INIT?idText_(f.enrollment):'',rem=String(f.remarks||'').trim().slice(0,1000);
  if(f.status===NONOWNER&&!rem)throw Error('Remarks are required for Non-Land Owner Farmer');
  if(cache_().get('import:'+norm_(d)))throw Error('This district is being updated; try again in 5 minutes');
  if(!KEYRE.test(String(key)))throw Error('Farmer not found');
  const ss=districtSs_(d),s=ss.getSheetByName('Farmers'),n=s.getLastRow()-1,hit=n>0&&s.getRange(2,1,n,1).createTextFinder(String(key)).matchEntireCell(true).matchCase(true).findNext();if(!hit)throw Error('Farmer not found; reload the list');
  const r=obj_(FARMER,s.getRange(hit.getRow(),1,1,FARMER.length).getDisplayValues()[0]);
  if(!a.admin&&!a.areas.some(x=>x[0]===d&&x[1]===r.m&&x[2]===r.v))throw Error('This farmer is not in your area');
  if(!'PD'.includes(r.st))throw Error('Only farmers who are Pending (Not Registered) need an update');
  const o={key:r.key,m:r.m,v:r.v,st:r.st,status:f.status,enrollment:eid,date:eid&&/^\d{4}-\d{2}-\d{2}$/.test(f.date||'')?f.date:'',remarks:rem,mobile:a.mobile,time:new Date().toISOString()};
  // appendRow is atomic, so many officers can save together without waiting for one lock. The leading ' keeps values as text.
  ss.getSheetByName('Feedback').appendRow(FEED.map(k=>o[k]===''?'':"'"+o[k]));cache_().put('dirty:'+norm_(d),'1',21600);
  return {status:o.status,enrollment:o.enrollment,date:o.date,remarks:o.remarks,time:o.time,track:''};
}

// ---------- counts ----------
function applyCounts_(d,ss,fb,fresh){ // call inside lock_. fresh: rebuilt village rows after a report upload
  const zero={init:0,non:0,conf:0,last:'',tM:0,tA:0,tP:0,tR:0,tN:0,tD:0,tC:0,dates:''},by={},tr=track_(ss),cut=day_(Date.now()-45*864e5),at=f=>by[f.m+'|'+f.v]||(by[f.m+'|'+f.v]={...zero,dates:{}});
  for(const k in fb){const f=fb[k];if(f.st==='X')continue;const c=at(f),i=f.status===INIT,t=day_(f.time);
    if('PD'.includes(f.st))c[i?'init':'non']++;else if(f.st==='G'&&i)c.conf++;if(t>c.last)c.last=t;if(i&&t>=cut)c.dates[t]=(c.dates[t]||0)+1}
  for(const k in tr){const f=fb[k];if(!f||f.st==='X'||f.enrollment!==tr[k].eid)continue;const c=at(f);c.tM++;c['t'+tr[k].res]++}
  const mine=fresh||readAreas_(d);mine.forEach(a=>{const c=by[a.m+'|'+a.v];Object.assign(a,zero,c,{dates:c?JSON.stringify(c.dates):''})});
  writeAreas_(d,mine.sort((x,y)=>x.m<y.m?-1:x.m>y.m?1:x.v<y.v?-1:1));
}
// Every 30 minutes: refresh counts of districts that had new updates
function tick(){
  const t0=Date.now();let any=false;for(const x of read_(main_(),'Districts',DIST)){const k='dirty:'+norm_(x.d);if(!cache_().get(k)||cache_().get('import:'+norm_(x.d)))continue;if(Date.now()-t0>240e3)break;
    cache_().remove(k);const ss=SpreadsheetApp.openById(x.id),fb=latest_(ss,x.d);lock_(()=>applyCounts_(x.d,ss,fb));any=true}
  if(any)bump_();
}

// ---------- admin: contacts ----------
// rows: [[d,m,v,mobile]]. Replaces every contact of that category; the other category stays.
function importContacts(token,cat,rows){
  const a=auth_(token,true);if(!['MAO','RSK'].includes(cat)||!Array.isArray(rows)||!rows.length||rows.length>50000)throw Error('Invalid contacts');
  const role=cat==='MAO'?'MAO':'VAA',list=rows.map(r=>({d:String(r[0]||'').trim(),m:String(r[1]||'').trim(),v:cat==='MAO'?'':String(r[2]||'').trim(),mobile:String(r[3]||'').trim(),role}));
  const bad=list.findIndex(c=>!c.d||!c.m||cat==='RSK'&&!c.v||!/^[6-9]\d{9}$/.test(c.mobile));if(bad>=0)throw Error('Row '+(bad+2)+' has a missing area or wrong mobile number. Nothing was changed.');
  lock_(()=>{const keep=read_(main_(),'Contacts',CONTACT).filter(c=>(c.role==='MAO')!==(cat==='MAO'));replace_(main_().getSheetByName('Contacts'),CONTACT,[...keep,...list])});
  bump_();audit_(a.mobile,'contacts',cat+': '+list.length);return {count:list.length};
}
// Villages where no RSK number matches by name: only the MAO can update them
function unmapped(token){
  auth_(token,true);const cs=read_(main_(),'Contacts',CONTACT),areas=areas_().filter(a=>a.pend),k2=(d,m)=>dist_(d)+'|'+norm_(m),by=new Map(),got=new Set(),mao=new Set(cs.filter(c=>c.role==='MAO').map(c=>k2(c.d,c.m)));
  areas.forEach(a=>{const k=k2(a.d,a.m);if(!by.has(k))by.set(k,[]);by.get(k).push(a)});
  cs.filter(c=>c.role!=='MAO').forEach(c=>rskAreas_(c,by.get(k2(c.d,c.m))||[]).forEach(a=>got.add(loc_(a))));
  return {total:areas.length,rows:areas.filter(a=>!got.has(loc_(a))).map(a=>[a.d,a.m,a.v,a.pend,mao.has(k2(a.d,a.m))?'Yes':'NO'])};
}

// ---------- admin: status report ----------
// The Registry tab keeps one 20-character record per farmer (16 key + 1 status + 3 village number), packed in few cells,
// so that uploads can be added without counting anybody twice. It holds no Aadhaar number.
const RW=20,CELL=40000;
function readReg_(ss,vs,put){const s=ss.getSheetByName('Registry');if(!s||s.getLastRow()<2)return;const c=s.getRange(1,1,s.getLastRow(),1).getDisplayValues().map(r=>r[0].slice(1)),V=JSON.parse(c[0].length?c.slice(0,c.indexOf('#')).join(''):'[]'),t=c.slice(c.indexOf('#')+1).join('');unpack_(t,V,put)}
function unpack_(t,V,put){for(let i=0;i<t.length;i+=RW)put('F'+t.substr(i,16),t[i+16],V[parseInt(t.substr(i+17,3),36)])}
function writeReg_(ss,V,t){
  const s=tab_(ss,'Registry',['data']),j=JSON.stringify(V),out=[];for(let i=0;i<j.length;i+=CELL)out.push(['z'+j.slice(i,i+CELL)]);out.push(['z#']);for(let i=0;i<t.length;i+=CELL)out.push(['z'+t.slice(i,i+CELL)]);
  const old=s.getLastRow();if(s.getMaxRows()<out.length)s.insertRowsAfter(s.getMaxRows(),out.length-s.getMaxRows());for(let i=0;i<out.length;i+=50){const p=out.slice(i,i+50);s.getRange(i+1,1,p.length,1).setValues(p)}if(old>out.length)s.getRange(out.length+1,1,old-out.length,1).clearContent();
}
// o: {d, vs:[[m,v]], reg:'packed records', named:[[key,name,phone,aad4]] for farmers not approved}. mode: replace | add
function importReport(token,o,mode,check){
  const a=auth_(token,true),d=String(o&&o.d||'').trim();
  if(!d||!['replace','add'].includes(mode)||!Array.isArray(o.vs)||!o.vs.length||o.vs.length>46655||typeof o.reg!=='string'||!o.reg.length||o.reg.length%RW||!Array.isArray(o.named)||o.named.some(r=>!Array.isArray(r)||r.length!==4||!KEYRE.test(r[0])||/\d{5,}/.test(String(r[3]))))throw Error('Invalid file');
  const known=props_().getProperty('KEY_CHECK');if(known&&known!==check)throw Error('Different secret key. Use the first key file, otherwise officers’ remarks would be lost.');if(!known)props_().setProperty('KEY_CHECK',String(check));
  const r=store_(d,o,mode);audit_(a.mobile,'report '+mode,d+': '+r.total);return r;
}
function store_(d,o,mode){
  const fk='import:'+norm_(d);cache_().put(fk,'1',600);
  try{
    const row=read_(main_(),'Districts',DIST).find(x=>x.d===d),ss=row?SpreadsheetApp.openById(row.id):SpreadsheetApp.create('ADSB Farmers - '+d);
    if(tab_(ss,'Feedback',FEED).getLastRow()>1)Utilities.sleep(5000); // let saves already in progress finish
    tab_(ss,'Feedback_History',FEED);tab_(ss,'Tracking',TRACK);tab_(ss,'Farmers',FARMER);const blank=ss.getSheetByName('Sheet1');if(blank&&!blank.getLastRow())ss.deleteSheet(blank);
    if(!row)lock_(()=>{const s=main_().getSheetByName('Districts');write_(s,DIST,[{d,id:ss.getId(),imported:'',farmers:0}],s.getLastRow()+1)});
    const all=new Map(),names=new Map();let before=0;
    if(mode==='add'){readReg_(ss,null,(k,st,p)=>all.set(k,[st,p]));before=all.size;read_(ss,'Farmers',FARMER).forEach(f=>names.set(f.key,[f.name,f.phone,f.aad4]))}
    unpack_(o.reg,o.vs,(k,st,p)=>{if(!p||!/[GPARCD]/.test(st))throw Error('Invalid file');all.set(k,[st,p])}); // the new report wins for a farmer who is already there
    o.named.forEach(r=>names.set(r[0],[r[1],r[2],r[3]]));
    const V=[],vi=new Map(),A=new Map(),list=[],reg=[],col={G:'reg',A:'appr',P:'pend',R:'rej',C:'chk',D:'pend'};
    all.forEach(([st,[m,v]],k)=>{const id=m+'|'+v;if(!vi.has(id)){vi.set(id,V.length);V.push([m,v]);A.set(id,{d,m,v,total:0,reg:0,appr:0,pend:0,rej:0,chk:0,start:0,cnt:0,draft:0})}
      const x=A.get(id);x.total++;x[col[st]]++;if(st==='D')x.draft++;reg.push(k.slice(1)+st+vi.get(id).toString(36).padStart(3,'0'));if(st!=='G'){const n=names.get(k)||['','',''];list.push({key:k,m,v,name:n[0],phone:n[1],aad4:n[2],st})}});
    list.sort((x,y)=>x.m<y.m?-1:x.m>y.m?1:x.v<y.v?-1:x.v>y.v?1:0).forEach((r,i)=>{const x=A.get(r.m+'|'+r.v);if(!x.cnt)x.start=i+2;x.cnt++});
    const F=ss.getSheetByName('Farmers');replace_(F,FARMER,list);SpreadsheetApp.flush();if(F.getLastRow()!==list.length+1)throw Error('Row count mismatch; upload this district again');
    writeReg_(ss,V,reg.join(''));
    // Remarks stay with the same farmer (same Aadhaar or Farmer ID), also when he comes back in a later report
    const log=read_(ss,'Feedback',FEED),last=new Map();log.forEach((f,i)=>last.set(f.key,i));const H=ss.getSheetByName('Feedback_History');write_(H,FEED,log.filter((f,i)=>last.get(f.key)!==i),H.getLastRow()+1);
    const keep=log.filter((f,i)=>last.get(f.key)===i).map(f=>{const r=all.get(f.key);return r?{...f,st:r[0],m:r[1][0],v:r[1][1]}:{...f,st:'X'}});replace_(ss.getSheetByName('Feedback'),FEED,keep);
    lock_(()=>{applyCounts_(d,ss,Object.fromEntries(keep.map(f=>[f.key,f])),[...A.values()]);replace_(main_().getSheetByName('Districts'),DIST,read_(main_(),'Districts',DIST).map(x=>x.d===d?{...x,imported:new Date().toISOString(),farmers:all.size}:x))});
    bump_();return {d,total:all.size,added:mode==='add'?all.size-before:all.size,remarks:keep.filter(f=>f.st!=='X').length};
  }finally{cache_().remove(fk)}
}
// After the last district. replace: districts that are not in the new report are emptied (their remarks stay stored).
function finishReport(token,mode,done,date){
  const a=auth_(token,true);if(!Array.isArray(done)||!done.length)throw Error('Nothing uploaded');const cleared=[];
  if(mode==='replace')for(const x of read_(main_(),'Districts',DIST))if(!done.includes(x.d)&&Number(x.farmers)){store_(x.d,{vs:[],reg:'',named:[]},'replace');cleared.push(x.d)}
  props_().setProperty('AS_ON',String(date||'').slice(0,40));bump_();audit_(a.mobile,'report finished',mode);return cleared;
}

// ---------- admin: Farmer ID Initiated tracking ----------
function initiated(token,d){
  auth_(token,true);const ss=districtSs_(d),fb=latest_(ss,d),want=Object.values(fb).filter(f=>f.status===INIT&&f.st!=='X');if(!want.length)return [];const names=new Map(read_(ss,'Farmers',FARMER).map(f=>[f.key,f.name]));
  return want.map(f=>[f.key,d,f.m,f.v,names.get(f.key)||'',/^\d{11}$/.test(f.enrollment)?f.enrollment:'',/^\d{11}$/.test(f.enrollment)?'':f.enrollment,f.date,f.remarks,f.time]);
}
// rows: [[key,res,fetched id,fetched name,checked id]]. Replaces the earlier result of the district. A result counts only while the officer's ID is still the one that was checked.
function importTracking(token,d,rows,on){
  const a=auth_(token,true);if(!Array.isArray(rows)||rows.some(r=>!Array.isArray(r)||r.length!==5||!KEYRE.test(r[0])||!/^[APRNDC]$/.test(r[1])))throw Error('Invalid tracking file');
  const ss=districtSs_(d),fb=latest_(ss,d),ok=rows.filter(r=>fb[r[0]]&&fb[r[0]].status===INIT&&fb[r[0]].enrollment===r[4]);
  lock_(()=>{replace_(tab_(ss,'Tracking',TRACK),TRACK,ok.map(r=>obj_(TRACK,r)));applyCounts_(d,ss,fb)});props_().setProperty('TRACK_ON',String(on||'').slice(0,40));bump_();audit_(a.mobile,'tracking',d+': '+ok.length);return {saved:ok.length,skipped:rows.length-ok.length};
}

// ---------- web ----------
function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('ADSB Farmer ID Monitoring').addMetaTag('viewport','width=device-width, initial-scale=1')}
function doPost(e){
  const API={overview,loginMobile,resumeSession,farmers,statusList,getActivity,saveFeedback,importContacts,unmapped,importReport,finishReport,initiated,importTracking};let out;
  try{const q=JSON.parse(e.postData.contents);if(!Object.prototype.hasOwnProperty.call(API,q.fn))throw Error('Unknown function');const r=API[q.fn].apply(null,Array.isArray(q.args)?q.args:[]);out={ok:true,data:r===undefined?null:r}}
  catch(x){out={ok:false,error:String(x&&x.message||x)}}
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}