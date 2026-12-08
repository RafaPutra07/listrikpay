// ListrikPay v1.6.0 — Google Apps Script V8 / Google Sheets.
// Install from the editor. Browser clients must use apiRequest only.
// MODULE: CONFIG
const APP_CONFIG = Object.freeze({
  name: 'ListrikPay', version: '1.6.0', timezone: 'Asia/Jakarta',
  currency: 'IDR', template: 'Index', schemaVersion: '1',
  sessionHours: 8, hashRounds: 1500, maxAmount: 1000000000,
  maxPageSize: 100, maxReportRows: 10000, seedTarget: 10
});
const SCHEMA_REGISTRY = Object.freeze({
  Users: { key: 'id', prefix: 'USR', headers: ['id','email','name','role','passwordSalt','passwordHash','active','mustChangePassword','failedAttempts','lockedUntil','createdAt','updatedAt','dataOrigin'] },
  Customers: { key: 'id', prefix: 'CUS', headers: ['id','customerNumber','name','meterNumber','tariff','power','address','phone','status','createdAt','updatedAt','createdBy','dataOrigin'] },
  Transactions: { key: 'id', prefix: 'TRX', headers: ['id','receiptNumber','customerId','customerNumber','customerName','tariff','power','period','bill','adminFee','penalty','total','status','paymentDate','paymentMethod','externalReference','notes','templateSnapshot','createdAt','updatedAt','createdBy','voidReason','replacementOf','requestKey','dataOrigin'] },
  Settings: { key: 'key', prefix: 'SET', headers: ['key','value','updatedAt','updatedBy'] },
  Sessions: { key: 'id', prefix: 'SES', headers: ['id','userId','tokenHash','createdAt','expiresAt','revokedAt'] },
  RateLimits: { key: 'key', prefix: 'RL', headers: ['key','windowStart','count'] },
  AuditLogs: { key: 'id', prefix: 'AUD', headers: ['id','actorId','action','entityId','detail','createdAt'] },
  MigrationJournal: { key: 'id', prefix: 'MIG', headers: ['id','version','detail','createdAt'] },
  SeedJournal: { key: 'id', prefix: 'SED', headers: ['id','version','detail','createdAt'] }
});
const DEFAULT_SETTINGS = Object.freeze({
  businessName: 'ListrikPay', businessAddress: '', businessPhone: '',
  receiptHeader: 'STRUK PEMBAYARAN LISTRIK',
  receiptFooter: 'Terima kasih atas pembayaran Anda.',
  logo: '', defaultAdminFee: 2500, theme: 'dark',
  showTariff: true, showPower: true, showReference: true
});
const SEED_REGISTRY = Object.freeze([
  { sheet: 'Customers', target: 10, order: 1, dependsOn: [], factory: seedCustomer_ },
  { sheet: 'Transactions', target: 10, order: 2, dependsOn: ['Customers'], factory: seedTransaction_ }
]);
// MODULE: ERRORS AND UTILITIES
function fail_(code, message, errors) {
  const e = new Error(message); e.appCode = code; e.fields = errors || {}; throw e;
}
function now_() { return new Date().toISOString(); }
function id_(prefix) { return prefix + '-' + Utilities.getUuid(); }
function props_() { return PropertiesService.getScriptProperties(); }
function digest_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8)
    .map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}
function equal_(a,b) {
  a=String(a); b=String(b); let diff=a.length^b.length;
  for(let i=0;i<Math.max(a.length,b.length);i++) diff|=(a.charCodeAt(i)||0)^(b.charCodeAt(i)||0);
  return diff===0;
}
function bool_(v) { return v === true || v === 'true' || v === 'TRUE'; }
function clean_(v,max,required,field) {
  if(v==null) v='';
  if(typeof v!=='string' && typeof v!=='number') fail_('VALIDATION_ERROR','Format data tidak valid.',{[field]:'Format tidak valid'});
  const s=String(v).trim();
  if((required && !s)||s.length>max||/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/.test(s)) fail_('VALIDATION_ERROR','Periksa isian data.',{[field]:'Wajib diisi atau melebihi batas'});
  return s;
}
function amount_(v,field) {
  if(v==null||v==='') fail_('VALIDATION_ERROR','Nominal wajib diisi.',{[field]:'Wajib diisi'});
  if(typeof v!=='number' && (typeof v!=='string'||!/^\d+$/.test(v))) fail_('VALIDATION_ERROR','Nominal harus bilangan bulat.',{[field]:'Angka tidak valid'});
  const n=Number(v);
  if(!Number.isSafeInteger(n)||n<0||n>APP_CONFIG.maxAmount) fail_('VALIDATION_ERROR','Nominal di luar batas.',{[field]:'Nominal tidak valid'});
  return n;
}
function period_(v) {
  const s=clean_(v,7,true,'period');
  if(!/^20\d{2}-(0[1-9]|1[0-2])$/.test(s)) fail_('VALIDATION_ERROR','Periode harus YYYY-MM.',{period:'Periode tidak valid'});
  return s;
}
function monthNow_() { return Utilities.formatDate(new Date(),APP_CONFIG.timezone,'yyyy-MM'); }
function dateNow_() { return Utilities.formatDate(new Date(),APP_CONFIG.timezone,'yyyy-MM-dd'); }
function date_(v) {
  const s=clean_(v,10,true,'paymentDate');
  if(!/^20\d{2}-\d{2}-\d{2}$/.test(s)) fail_('VALIDATION_ERROR','Tanggal tidak valid.');
  const d=new Date(s+'T00:00:00Z');
  if(isNaN(d.getTime())||d.toISOString().slice(0,10)!==s||s>dateNow_()) fail_('VALIDATION_ERROR','Tanggal pembayaran tidak valid atau di masa depan.');
  return s;
}
function enum_(v,allowed,field) {
  if(allowed.indexOf(v)<0) fail_('VALIDATION_ERROR','Pilihan tidak valid.',{[field]:'Pilihan tidak valid'});
  return v;
}
function json_(s,fallback) { try { return JSON.parse(String(s)); } catch(e) { return fallback; } }
function escapeHtml_(s) { return String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c])); }
function safeCell_(v) {
  // Prevent spreadsheet formula injection, including leading apostrophes.
  if(typeof v==='string' && /^[\s]*[=+\-@']/.test(v)) return "'"+v;
  return v==null?'':v;
}
function logError_(kind,errorId,e) {
  // Do not log payloads, passwords, session tokens or property values.
  let detail=String(e&&e.stack||e&&e.message||e||'');
  ['SPREADSHEET_ID','PASSWORD_PEPPER','INITIAL_ADMIN_PASSWORD','RESET_ADMIN_PASSWORD','ADMIN_TEMP_PASSWORD'].forEach(k=>{
    const v=props_().getProperty(k); if(v) detail=detail.split(v).join('[REDACTED]');
  });
  console.error(JSON.stringify({kind,errorId,timestamp:now_(),detail}));
}
// MODULE: CACHE AND LOCKS
// Read caches contain authorized response data only, never password hashes or sessions.
const PERF = Object.freeze({
  stateKey:'LP_PERF_STATE_V11', prefix:'LP12:', maxChars:30000,
  ttl:{'dashboard.get':60,'customers.list':300,'transactions.list':30,'reports.get':60,'settings.get':900},
  readActions:['dashboard.get','customers.list','customers.get','transactions.list','transactions.get','reports.get','settings.get','app.bootstrap'],
  domains:{'dashboard.get':['Customers','Transactions'],'customers.list':['Customers'],'customers.get':['Customers'],
    'transactions.list':['Transactions'],'transactions.get':['Transactions'],'reports.get':['Transactions'],
    'settings.get':['Settings'],'app.bootstrap':['Customers','Transactions','Settings']}
});
// Per-execution memoization. Never share raw rows between invocations.
let LP_RUN = {spreadsheet:null,sheets:{},rows:{},headers:{},locked:false,dirty:null,dirtyDomains:new Set(),cacheEvents:[],cacheWarnings:0,readCacheBatch:null};
function resetRun_(){LP_RUN={spreadsheet:null,sheets:{},rows:{},headers:{},locked:false,dirty:null,dirtyDomains:new Set(),cacheEvents:[],cacheWarnings:0,readCacheBatch:null};}
function perfState_(){
  const raw=props_().getProperty(PERF.stateKey);
  if(!raw)return {dirty:false,startedAt:0,versions:{Customers:'0',Transactions:'0',Settings:'0',Auth:'0'}};
  const state=json_(raw,null);
  if(!state||!state.versions||typeof state.dirty!=='boolean'||['Customers','Transactions','Settings'].some(k=>typeof state.versions[k]!=='string'))
    fail_('BUSY','Cache perlu diperbarui. Hubungi administrator.');
  if(typeof state.versions.Auth!=='string')state.versions.Auth='0';
  return state;
}
function writePerfState_(state){props_().setProperty(PERF.stateKey,JSON.stringify(state));}
function resetPerfState_(){
  const stamp=Utilities.getUuid();
  const state={dirty:false,startedAt:0,versions:{Customers:stamp,Transactions:stamp,Settings:stamp,Auth:stamp}};
  writePerfState_(state);return state;
}
function beginDataMutation_(name){
  if(['Users','Sessions'].includes(name))name='Auth';
  if(!['Customers','Transactions','Settings','Auth'].includes(name))return;
  if(!LP_RUN.locked)fail_('INTERNAL_ERROR','Perubahan data memerlukan lock.');
  if(LP_RUN.dirtyDomains.has(name))return;
  if(!LP_RUN.dirty)LP_RUN.dirty=perfState_();
  const state=LP_RUN.dirty;
  state.dirty=true;state.startedAt=Date.now();state.versions[name]=Utilities.getUuid();
  // Publish a new generation before modifying Sheets. No read can cache a partial write.
  writePerfState_(state);LP_RUN.dirtyDomains.add(name);
}
function locked_(fn) {
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(25000))fail_('BUSY','Sistem sedang sibuk. Coba kembali.');
  LP_RUN.locked=true;
  try {
    // A previous execution could have been terminated before its finally block.
    // Acquiring the lock proves there is no active writer using this protocol.
    let stale=false;
    try{stale=perfState_().dirty;}catch(e){if(e.appCode!=='BUSY')throw e;stale=true;}
    if(stale){SpreadsheetApp.flush();resetPerfState_();}
    return fn();
  } finally {
    try {
      SpreadsheetApp.flush();
      if(LP_RUN.dirty){LP_RUN.dirty.dirty=false;LP_RUN.dirty.startedAt=0;writePerfState_(LP_RUN.dirty);}
    } finally {LP_RUN.locked=false;LP_RUN.dirty=null;LP_RUN.dirtyDomains.clear();lock.releaseLock();}
  }
}
function readableState_(){
  let state=perfState_();
  if(state.dirty&&Date.now()-Number(state.startedAt)>420000){
    // Recover only after an abandoned execution, while holding the write lock.
    const lock=LockService.getScriptLock();
    if(lock.tryLock(50))try{state=perfState_();if(state.dirty){SpreadsheetApp.flush();state=resetPerfState_();}}finally{lock.releaseLock();}
  }
  if(state.dirty)fail_('BUSY','Data sedang diperbarui. Coba kembali sebentar lagi.');
  return state;
}
function sameVersions_(before,after,domains){return !after.dirty&&domains.every(k=>before.versions[k]===after.versions[k]);}
function cacheParams_(action,p){
  const o={};
  if(action==='dashboard.get'||action==='reports.get')o.period=period_(p.period||monthNow_());
  if(action==='customers.list'){
    o.search=clean_(p.search,100,false,'search').toLowerCase();
    o.status=p.status?enum_(p.status,['ACTIVE','ARCHIVED','ALL'],'status'):'ACTIVE';
  }
  if(action==='transactions.list'){
    o.search=clean_(p.search,120,false,'search').toLowerCase();
    o.period=p.period?period_(p.period):'';
    o.status=p.status?enum_(p.status,['PAID','VOID','ALL'],'status'):'ALL';
  }
  if(['customers.list','transactions.list','reports.get'].includes(action)){
    o.page=Math.max(1,Math.min(100000,Math.floor(Number(p.page)||1)));
    o.pageSize=Math.max(1,Math.min(APP_CONFIG.maxPageSize,Math.floor(Number(p.pageSize)||25)));
  }
  return o;
}
function dataCacheKey_(action,args,ctx,state){
  const generations=PERF.domains[action].map(k=>state.versions[k]);
  return PERF.prefix+'data:'+digest_(JSON.stringify([ctx.user.id,action,args,generations]));
}
function cachedRead_(action,p,ctx,state,handler){
  const ttl=PERF.ttl[action];
  if(!ttl)return handler(p,ctx);
  const args=cacheParams_(action,p);
  const key=dataCacheKey_(action,args,ctx,state);
  let cache=null;
  try {
    cache=CacheService.getScriptCache();
    const raw=LP_RUN.readCacheBatch?LP_RUN.readCacheBatch[key]??null:cache.get(key);
    if(raw!==null){const result=json_(raw,null);if(result&&result.ok===true&&'data' in result){LP_RUN.cacheEvents.push('HIT');return result.data;}}
  }catch(e){LP_RUN.cacheWarnings++;}
  const data=handler(args,ctx);
  LP_RUN.cacheEvents.push('MISS');
  // Conservative bound (UTF-8 max 3 bytes per JS code unit) below 100 KB/key.
  try{const raw=JSON.stringify({ok:true,data});if(cache&&raw.length<=PERF.maxChars)cache.put(key,raw,action==='reports.get'&&args.period!==monthNow_()?300:ttl);else LP_RUN.cacheEvents.push('BYPASS');}catch(e){LP_RUN.cacheWarnings++;}
  return data;
}
function readRateBatch_(actor,action,route){
  const specs=[['api:'+actor,180,60000]];
  if(route.limit)specs.push([action+':'+actor,route.limit,route.window||60000]);
  const now=Date.now(),keys=specs.map(([k,l,w])=>PERF.prefix+'rate:'+digest_(k+':'+Math.floor(now/w)));
  try{
    const cache=CacheService.getScriptCache(),old=cache.getAll(keys),values={};
    keys.forEach((k,i)=>{const n=Number(old[k]||0);if(n>=specs[i][1])fail_('RATE_LIMITED','Terlalu banyak permintaan. Coba kembali beberapa saat.');values[k]=String(n+1);});
    cache.putAll(values,Math.ceil(Math.max(...specs.map(r=>r[2]))/1000)+1);
  }catch(e){if(e.appCode)throw e;LP_RUN.cacheWarnings++;}
}
// Only read calls can use a short-lived, generation-fenced authorization cache.
// All writes, printing, exports, login, and password changes use durable auth_().
function authCacheKey_(token,state){return PERF.prefix+'auth:'+digest_(token+'|'+state.versions.Auth);}
function cacheAuth_(token,state,user,expiresAt){
  try{CacheService.getScriptCache().put(authCacheKey_(token,state),JSON.stringify({user:userView_(user),expiresAt}),20);}catch(e){LP_RUN.cacheWarnings++;}
}
function readAuth_(token,state){
  if(typeof token!=='string'||token.length!==108)fail_('UNAUTHENTICATED','Silakan masuk kembali.');
  let hit=null;
  try{hit=json_(CacheService.getScriptCache().get(authCacheKey_(token,state)),null);}catch(e){LP_RUN.cacheWarnings++;}
  if(hit&&hit.user&&hit.user.role==='ADMIN'&&Date.parse(hit.expiresAt)>Date.now()){
    LP_RUN.cacheEvents.push('AUTH_HIT');return {user:hit.user};
  }
  const ctx=auth_(token);
  cacheAuth_(token,state,ctx.user,ctx.session.expiresAt);
  LP_RUN.cacheEvents.push('AUTH_MISS');return ctx;
}
function readDispatch_(action,p,ctx,state){
  if(action==='auth.me')return userView_(ctx.user);
  if(action==='app.bootstrap'){
    const user=userView_(ctx.user);
    if(user.mustChangePassword)return {user,settings:null,dashboard:null};
    const pageSize=20,period=period_(p.period||monthNow_());
    const specs=[['settings.get',{},settings_],['dashboard.get',{period},dashboard_]];
    if(p.includeLists===true)specs.push(['customers.list',{search:'',status:'ACTIVE',page:1,pageSize},listCustomers_],
      ['transactions.list',{search:'',status:'ALL',period:'',page:1,pageSize},listTransactions_],
      ['reports.get',{period,page:1,pageSize},report_]);
    // One cache lookup for the complete initial bundle. Missing entries fall back to Sheets.
    try{const keys=specs.map(([a,args])=>dataCacheKey_(a,cacheParams_(a,args),ctx,state));LP_RUN.readCacheBatch=CacheService.getScriptCache().getAll(keys);}catch(e){LP_RUN.cacheWarnings++;}
    try{const values=specs.map(([a,args,handler])=>cachedRead_(a,args,ctx,state,handler));
      const data={user,settings:values[0],dashboard:values[1]};
      if(p.includeLists===true)data.preloaded={customers:values[2],history:values[3],reports:values[4]};
      return data;
    }finally{LP_RUN.readCacheBatch=null;}
  }
  return cachedRead_(action,p,ctx,state,API_ROUTES[action].handler);
}
// Explicit owner-only operation; no rows, passwords, or sessions are modified.
function clearPerformanceCache(){return operatorResult_('clearPerformanceCache',()=>locked_(()=>{resetPerfState_();return {status:'PASS',message:'Generasi cache diperbarui. Data asli tetap utuh.'};}));}
// MODULE: ENVIRONMENT AND REPOSITORIES
function getSpreadsheet_() {
  if(LP_RUN.spreadsheet)return LP_RUN.spreadsheet;
  const id=props_().getProperty('SPREADSHEET_ID');
  if(!id) fail_('NOT_INITIALIZED','Database belum disiapkan.');
  if(!LP_RUN.spreadsheet)LP_RUN.spreadsheet=SpreadsheetApp.openById(id);
  return LP_RUN.spreadsheet;
}
function sheet_(name) {
  if(!Object.prototype.hasOwnProperty.call(SCHEMA_REGISTRY,name)) fail_('INTERNAL_ERROR','Tabel tidak valid.');
  const sh=LP_RUN.sheets[name]||(LP_RUN.sheets[name]=getSpreadsheet_().getSheetByName(name));
  if(!sh) fail_('NOT_INITIALIZED','Struktur database belum lengkap.');
  return sh;
}
function headers_(sh) {
  if(sh.getLastColumn()===0) return [];
  return sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);
}
function rows_(name) {
  if(Object.prototype.hasOwnProperty.call(LP_RUN.rows,name))return LP_RUN.rows[name];
  const grid=sheet_(name).getDataRange().getValues();
  const h=(grid[0]||[]).map(String);LP_RUN.headers[name]=h;
  const data=grid.slice(1).map((row,i)=>{
    const o={_row:i+2};h.forEach((key,j)=>{o[key]=row[j] instanceof Date?row[j].toISOString():row[j];});return o;
  }).filter(o=>o[SCHEMA_REGISTRY[name].key]!==''&&o[SCHEMA_REGISTRY[name].key]!=null);
  LP_RUN.rows[name]=data;
  return data;
}
function find_(name,key) {
  return rows_(name).find(x=>String(x[SCHEMA_REGISTRY[name].key])===String(key))||null;
}
function publicRow_(r) { const o=Object.assign({},r); delete o._row; return o; }
function ensureGrid_(sh,row,col) {
  if(sh.getMaxRows()<row) sh.insertRowsAfter(sh.getMaxRows(),row-sh.getMaxRows());
  if(sh.getMaxColumns()<col) sh.insertColumnsAfter(sh.getMaxColumns(),col-sh.getMaxColumns());
}
function insertBatch_(name,records) {
  if(!records.length) return;
  const sh=sheet_(name), h=LP_RUN.headers[name]||(LP_RUN.headers[name]=headers_(sh)), start=sh.getLastRow()+1;
  ensureGrid_(sh,start+records.length-1,h.length);
  const memo=LP_RUN.rows[name];
  beginDataMutation_(name);delete LP_RUN.rows[name];
  const range=sh.getRange(start,1,records.length,h.length);
  range.setNumberFormat('@');
  range.setValues(records.map(o=>h.map(k=>safeCell_(o[k]))));
  if(memo&&['RateLimits','Settings'].includes(name))LP_RUN.rows[name]=memo.concat(records.map((o,i)=>Object.assign({_row:start+i},o)));
}
function insert_(name,record) { insertBatch_(name,[record]); return record; }
function update_(name,record,patch) {
  const sh=sheet_(name),h=LP_RUN.headers[name]||(LP_RUN.headers[name]=headers_(sh));
  const cells=Object.keys(patch).map(k=>{
    const col=h.indexOf(k)+1;
    if(!col)fail_('INTERNAL_ERROR','Kolom database belum tersedia.');
    return {col,value:safeCell_(patch[k])};
  });
  if(cells.length){
    const memo=LP_RUN.rows[name];
    beginDataMutation_(name);delete LP_RUN.rows[name];
    // Keep semantic write order (e.g. VOID status last); batch adjacent cells only.
    let group=[];
    const write=()=>{if(!group.length)return;const range=sh.getRange(record._row,group[0].col,1,group.length);range.setNumberFormat('@');range.setValues([group.map(c=>c.value)]);group=[];};
    cells.forEach(c=>{if(group.length&&c.col!==group[group.length-1].col+1)write();group.push(c);});write();
    if(memo&&['RateLimits','Settings'].includes(name))LP_RUN.rows[name]=memo.map(r=>r._row===record._row?Object.assign({},r,patch):r);
  }
  return Object.assign({},record,patch);
}
function upsert_(name,record) {
  const old=find_(name,record[SCHEMA_REGISTRY[name].key]);
  return old?update_(name,old,record):insert_(name,record);
}
function removeRows_(name,predicate) {
  const sh=sheet_(name), targets=rows_(name).filter(predicate).map(r=>r._row).sort((a,b)=>b-a);
  if(targets.length){beginDataMutation_(name);delete LP_RUN.rows[name];}
  targets.forEach(n=>sh.deleteRow(n)); return targets.length;
}
// MODULE: AUDIT
function audit_(actor,action,entity,detail) {
  const serialized=JSON.stringify(detail||{});
  insert_('AuditLogs',{id:id_('AUD'),actorId:actor||'SYSTEM',action,entityId:entity||'',detail:serialized.slice(0,30000),createdAt:now_()});
}
function auditSafe_(actor,action,entity,detail) {
  try { audit_(actor,action,entity,detail); } catch(e) { logError_('AUDIT_FAILURE',id_('ERR'),e); }
}
// MODULE: ENTRY
function doGet() {
  const errorId=id_('ERR');
  try {
    // The HTML shell has no server scriptlets. Do not open Sheets just to show login.
    // checkDeploymentReadiness() still verifies actual access to the database.
    if(!props_().getProperty('SPREADSHEET_ID'))return errorPage_('NOT_INITIALIZED',errorId,new Error('Database configuration missing'),'Database belum diinisialisasi. Hubungi pengelola.');
    let html;
    try { html=HtmlService.createHtmlOutputFromFile(APP_CONFIG.template); }
    catch(e) { return errorPage_('TEMPLATE_MISSING',errorId,e,'File Index.html belum tersedia. Hubungi pengelola.'); }
    return html.setTitle(APP_CONFIG.name).addMetaTag('viewport','width=device-width, initial-scale=1');
  } catch(e) { return errorPage_('RUNTIME_ERROR',errorId,e,'Sistem mengalami gangguan. Coba kembali.'); }
}
function errorPage_(kind,errorId,e,message) {
  logError_(kind,errorId,e);
  return HtmlService.createHtmlOutput('<!doctype html><html lang="id"><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>ListrikPay</title><main style="font:16px system-ui;max-width:480px;margin:64px auto;padding:24px;color:#281849"><h1>ListrikPay</h1><p>'+escapeHtml_(message)+'</p><p>Kode referensi: '+escapeHtml_(errorId)+'</p></main></html>').setTitle('ListrikPay');
}
// MODULE: AUTH AND SESSIONS
function passwordHash_(password,salt) {
  const pepper=props_().getProperty('PASSWORD_PEPPER');
  if(!pepper) fail_('NOT_INITIALIZED','Konfigurasi keamanan belum tersedia.');
  let h=digest_(salt+'|'+password+'|'+pepper);
  for(let i=1;i<APP_CONFIG.hashRounds;i++) h=digest_(h+'|'+salt+'|'+pepper);
  return h;
}
function passwordInput_(v) {
  if(typeof v!=='string'||v.length<14||v.length>128||!/[a-zA-Z]/.test(v)||!/[0-9]/.test(v)) fail_('VALIDATION_ERROR','Password harus 14–128 karakter, dengan huruf dan angka.');
  return v;
}
function email_(v) {
  const s=clean_(v,254,true,'email').toLowerCase();
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s)) fail_('VALIDATION_ERROR','Alamat email tidak valid.');
  return s;
}
function userView_(u) { return {id:u.id,email:u.email,name:u.name,role:u.role,mustChangePassword:bool_(u.mustChangePassword)}; }
function createSession_(u) {
  const token=Utilities.getUuid()+Utilities.getUuid()+Utilities.getUuid();
  const record={id:id_('SES'),userId:u.id,tokenHash:digest_(token),createdAt:now_(),expiresAt:new Date(Date.now()+APP_CONFIG.sessionHours*3600000).toISOString(),revokedAt:''};
  insert_('Sessions',record);
  return {sessionToken:token,expiresAt:record.expiresAt,user:userView_(u)};
}
function auth_(token) {
  if(typeof token!=='string'||token.length!==108) fail_('UNAUTHENTICATED','Silakan masuk kembali.');
  const hash=digest_(token);
  const session=rows_('Sessions').find(s=>equal_(s.tokenHash,hash));
  if(!session||session.revokedAt) fail_('UNAUTHENTICATED','Silakan masuk kembali.');
  if(Date.parse(session.expiresAt)<=Date.now()||!Number.isFinite(Date.parse(session.expiresAt))) fail_('SESSION_EXPIRED','Sesi berakhir. Silakan masuk kembali.');
  const user=find_('Users',session.userId);
  if(!user||!bool_(user.active)||user.role!=='ADMIN') fail_('FORBIDDEN','Akses ditolak.');
  return {user,session};
}
function revokeUserSessions_(userId) {
  rows_('Sessions').filter(s=>s.userId===userId&&!s.revokedAt).forEach(s=>update_('Sessions',s,{revokedAt:now_()}));
}
// MODULE: RATE LIMIT
function rate_(key,limit,windowMs) {
  const old=find_('RateLimits',key), now=Date.now();
  const start=old?Number(old.windowStart):0;
  if(!old||!Number.isFinite(start)||now-start>=windowMs) {
    upsert_('RateLimits',{key,windowStart:now,count:1}); return;
  }
  const count=Number(old.count)||0;
  if(count>=limit) fail_('RATE_LIMITED','Terlalu banyak permintaan. Coba kembali beberapa saat.');
  update_('RateLimits',old,{count:count+1});
}
function login_(p) {
  let identifier;
  try {
    identifier=clean_(p.username || p.email,254,true,'username').toLowerCase();
    if(identifier!=='admin') identifier=email_(identifier);
  } catch(e) { fail_('UNAUTHENTICATED','Username atau password salah.'); }
  if(typeof p.password!=='string'||p.password.length>128||!p.password) fail_('UNAUTHENTICATED','Username atau password salah.');
  rate_('login-global',80,60000);
  const aliasId=props_().getProperty('ADMIN_LOGIN_USER_ID');
  const u=rows_('Users').find(r=>identifier==='admin'
    ? !!aliasId && r.id===aliasId
    : String(r.email).toLowerCase()===identifier);
  rate_('login:'+digest_(u?String(u.email).toLowerCase():identifier),8,900000);
  // Compute a dummy digest for unknown accounts to reduce timing differences.
  const hash=passwordHash_(p.password,u?u.passwordSalt:'unknown-account');
  const valid=u&&bool_(u.active)&&u.role==='ADMIN'&&!(Date.parse(u.lockedUntil)>Date.now())&&equal_(hash,u.passwordHash);
  if(!valid) {
    if(u&&!(Date.parse(u.lockedUntil)>Date.now())) {
      const n=(Number(u.failedAttempts)||0)+1;
      update_('Users',u,{failedAttempts:n>=5?0:n,lockedUntil:n>=5?new Date(Date.now()+900000).toISOString():'',updatedAt:now_()});
    }
    auditSafe_(u?u.id:'ANONYMOUS','LOGIN_FAILED','',{});
    fail_('UNAUTHENTICATED','Username atau password salah.');
  }
  if(Number(u.failedAttempts)||u.lockedUntil)update_('Users',u,{failedAttempts:0,lockedUntil:'',updatedAt:now_()});
  const result=createSession_(u);
  auditSafe_(u.id,'LOGIN','',{});
  return result;
}
function changePassword_(p,ctx) {
  if(typeof p.currentPassword!=='string'||p.currentPassword.length>128) fail_('VALIDATION_ERROR','Password saat ini tidak valid.');
  if(!equal_(passwordHash_(p.currentPassword,ctx.user.passwordSalt),ctx.user.passwordHash)) fail_('UNAUTHENTICATED','Password saat ini salah.');
  const password=passwordInput_(p.newPassword);
  if(password===p.currentPassword) fail_('VALIDATION_ERROR','Gunakan password baru yang berbeda.');
  const salt=Utilities.getUuid();
  update_('Users',ctx.user,{passwordSalt:salt,passwordHash:passwordHash_(password,salt),mustChangePassword:false,updatedAt:now_()});
  revokeUserSessions_(ctx.user.id);
  auditSafe_(ctx.user.id,'PASSWORD_CHANGED','',{});
  return {reauthenticate:true};
}
// MODULE: VALIDATION AND CUSTOMER SERVICE
function customerInput_(p) {
  const number=clean_(p.customerNumber,24,true,'customerNumber');
  if(!/^\d{8,24}$/.test(number)) fail_('VALIDATION_ERROR','ID pelanggan harus 8–24 digit.');
  const meter=clean_(p.meterNumber,24,false,'meterNumber');
  if(meter&&!/^\d{6,24}$/.test(meter)) fail_('VALIDATION_ERROR','Nomor meter tidak valid.');
  return {customerNumber:number,name:clean_(p.name,100,true,'name'),meterNumber:meter,
    tariff:clean_(p.tariff,24,false,'tariff'),power:amount_(p.power==null||p.power===''?0:p.power,'power'),
    address:clean_(p.address,250,false,'address'),phone:clean_(p.phone,30,false,'phone')};
}
function live_(r) { return r.dataOrigin!=='DEMO ONLY'; }
function getCustomer_(id) {
  const r=find_('Customers',clean_(id,100,true,'id'));
  if(!r||!live_(r)) fail_('NOT_FOUND','Pelanggan tidak ditemukan.');
  return r;
}
function listPage_(records,p) {
  const page=Math.max(1,Math.min(100000,Math.floor(Number(p.page)||1)));
  const pageSize=Math.max(1,Math.min(APP_CONFIG.maxPageSize,Math.floor(Number(p.pageSize)||25)));
  return {items:records.slice((page-1)*pageSize,page*pageSize).map(publicRow_),total:records.length,page,pageSize};
}
function listCustomers_(p) {
  const q=clean_(p.search,100,false,'search').toLowerCase();
  const status=p.status?enum_(p.status,['ACTIVE','ARCHIVED','ALL'],'status'):'ACTIVE';
  return listPage_(rows_('Customers').filter(live_).filter(r=>(status==='ALL'||r.status===status)&&[r.name,r.customerNumber,r.meterNumber].join(' ').toLowerCase().includes(q)).sort((a,b)=>String(a.name).localeCompare(String(b.name),'id')),p);
}
function saveCustomer_(p,ctx) {
  const data=customerInput_(p), old=p.id?getCustomer_(p.id):null;
  if(rows_('Customers').some(r=>String(r.customerNumber)===data.customerNumber&&(!old||r.id!==old.id))) fail_('CONFLICT','ID pelanggan sudah terdaftar.');
  if(data.meterNumber&&rows_('Customers').some(r=>String(r.meterNumber)===data.meterNumber&&(!old||r.id!==old.id))) fail_('CONFLICT','Nomor meter sudah terdaftar.');
  let result;
  if(old) result=update_('Customers',old,Object.assign({},data,{updatedAt:now_()}));
  else result=insert_('Customers',Object.assign({},data,{id:id_('CUS'),status:'ACTIVE',createdAt:now_(),updatedAt:now_(),createdBy:ctx.user.id,dataOrigin:'LIVE'}));
  auditSafe_(ctx.user.id,old?'CUSTOMER_UPDATED':'CUSTOMER_CREATED',result.id,{});
  return publicRow_(result);
}
function setCustomerStatus_(p,ctx) {
  if(p.confirm!==true) fail_('VALIDATION_ERROR','Konfirmasi perubahan status terlebih dahulu.');
  const r=getCustomer_(p.id), status=enum_(p.status,['ACTIVE','ARCHIVED'],'status');
  const result=update_('Customers',r,{status,updatedAt:now_()});
  auditSafe_(ctx.user.id,'CUSTOMER_STATUS',r.id,{from:r.status,to:status}); return publicRow_(result);
}
// MODULE: SETTINGS AND RECEIPT TEMPLATE
function settings_() {
  const data=Object.assign({},DEFAULT_SETTINGS);
  rows_('Settings').forEach(r=>{if(Object.prototype.hasOwnProperty.call(DEFAULT_SETTINGS,r.key)) data[r.key]=json_(r.value,DEFAULT_SETTINGS[r.key]);});
  return data;
}
function settingsInput_(p) {
  const o={};
  const limits={businessName:80,businessAddress:200,businessPhone:30,receiptHeader:80,receiptFooter:250};
  Object.keys(limits).forEach(k=>{if(Object.prototype.hasOwnProperty.call(p,k)) o[k]=clean_(p[k],limits[k],k==='businessName'||k==='receiptHeader',k);});
  if('defaultAdminFee' in p) o.defaultAdminFee=amount_(p.defaultAdminFee,'defaultAdminFee');
  if('theme' in p) o.theme=enum_(p.theme,['dark','light'],'theme');
  ['showTariff','showPower','showReference'].forEach(k=>{if(k in p){if(typeof p[k]!=='boolean') fail_('VALIDATION_ERROR','Pengaturan tidak valid.'); o[k]=p[k];}});
  if('logo' in p) {
    const s=clean_(p.logo,30000,false,'logo');
    if(s&&!/^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/]+={0,2}$/.test(s)) fail_('VALIDATION_ERROR','Logo harus PNG, JPG atau WebP yang sudah diperkecil.');
    o.logo=s;
  }
  return o;
}
function saveSettings_(p,ctx) {
  const values=settingsInput_(p);
  Object.keys(values).forEach(k=>upsert_('Settings',{key:k,value:JSON.stringify(values[k]),updatedAt:now_(),updatedBy:ctx.user.id}));
  auditSafe_(ctx.user.id,'SETTINGS_UPDATED','',{fields:Object.keys(values)}); return settings_();
}
// MODULE: TRANSACTIONS AND WORKFLOWS
function transactionView_(r) {
  const o=publicRow_(r); delete o.requestKey;
  o.template=json_(o.templateSnapshot,DEFAULT_SETTINGS); delete o.templateSnapshot;
  return o;
}
function transactionSummary_(r) {
  const o=publicRow_(r); delete o.requestKey; delete o.templateSnapshot; return o;
}
function getTransaction_(id) {
  const r=find_('Transactions',clean_(id,100,true,'id'));
  if(!r||!live_(r)) fail_('NOT_FOUND','Transaksi tidak ditemukan.');
  return r;
}
function transactionInput_(p) {
  const bill=amount_(p.bill,'bill'), adminFee=amount_(p.adminFee,'adminFee'), penalty=amount_(p.penalty==null?0:p.penalty,'penalty');
  if(bill+adminFee+penalty<=0) fail_('VALIDATION_ERROR','Total pembayaran harus lebih dari nol.');
  return {period:period_(p.period),bill,adminFee,penalty,total:bill+adminFee+penalty,
    paymentDate:date_(p.paymentDate||dateNow_()),paymentMethod:enum_(p.paymentMethod||'CASH',['CASH','TRANSFER','OTHER'],'paymentMethod'),
    externalReference:clean_(p.externalReference,100,false,'externalReference'),notes:clean_(p.notes,300,false,'notes')};
}
function requestKey_(p) {
  const key=clean_(p.requestKey,100,true,'requestKey');
  if(!/^[A-Za-z0-9_-]{16,100}$/.test(key)) fail_('VALIDATION_ERROR','Kode permintaan tidak valid.');
  return key;
}
function createTransaction_(p,ctx) {
  if(p.confirmReceived!==true) fail_('VALIDATION_ERROR','Konfirmasi pembayaran telah diterima.');
  const key=requestKey_(p), data=transactionInput_(p), customer=getCustomer_(p.customerId);
  const all=rows_('Transactions');
  const prior=all.find(r=>r.requestKey===key&&r.createdBy===ctx.user.id&&live_(r));
  if(prior) {
    if(prior.customerId!==customer.id||String(prior.replacementOf||'')!==String(p.replacementOf||'')||['period','bill','adminFee','penalty','paymentDate','paymentMethod','externalReference','notes'].some(k=>String(prior[k])!==String(data[k]))) fail_('CONFLICT','Kode permintaan sudah digunakan untuk data berbeda.');
    return transactionView_(prior);
  }
  if(customer.status!=='ACTIVE') fail_('CONFLICT','Pelanggan sudah diarsipkan.');
  if(all.some(r=>live_(r)&&r.customerId===customer.id&&r.period===data.period&&r.status==='PAID')) fail_('CONFLICT','Pembayaran periode ini sudah tercatat.');
  const replacementOf=p.replacementOf?clean_(p.replacementOf,100,true,'replacementOf'):'';
  if(replacementOf) {
    const old=getTransaction_(replacementOf);
    if(old.status!=='VOID'||old.customerId!==customer.id||old.period!==data.period) fail_('CONFLICT','Transaksi pengganti harus merujuk pada transaksi batal dengan pelanggan dan periode yang sama.');
    if(all.some(r=>r.replacementOf===old.id&&r.status==='PAID')) fail_('CONFLICT','Transaksi pengganti sudah tersedia.');
  }
  const id=id_('TRX'), receiptNumber='LP-'+data.period.replace('-','')+'-'+id.slice(4).toUpperCase();
  const record=Object.assign({},data,{id,receiptNumber,customerId:customer.id,customerNumber:customer.customerNumber,customerName:customer.name,tariff:customer.tariff,power:customer.power,status:'PAID',templateSnapshot:JSON.stringify(settings_()),createdAt:now_(),updatedAt:now_(),createdBy:ctx.user.id,voidReason:'',replacementOf,requestKey:key,dataOrigin:'LIVE'});
  insert_('Transactions',record);
  auditSafe_(ctx.user.id,'PAYMENT_RECORDED',id,{total:data.total,period:data.period,replacementOf});
  return transactionView_(record);
}
function voidTransaction_(p,ctx) {
  if(p.confirm!==true) fail_('VALIDATION_ERROR','Konfirmasi pembatalan terlebih dahulu.');
  const reason=clean_(p.reason,300,true,'reason'), r=getTransaction_(p.id);
  if(r.status==='VOID') {
    if(r.voidReason===reason) return transactionView_(r);
    fail_('CONFLICT','Transaksi sudah dibatalkan.');
  }
  if(r.status!=='PAID') fail_('CONFLICT','Status transaksi tidak dapat diubah.');
  // Write the reason first and status last; original amounts stay intact.
  const result=update_('Transactions',r,{voidReason:reason,updatedAt:now_(),status:'VOID'});
  auditSafe_(ctx.user.id,'PAYMENT_VOIDED',r.id,{reason,total:Number(r.total)});
  return transactionView_(result);
}
function filteredTransactions_(p) {
  const q=clean_(p.search,120,false,'search').toLowerCase();
  const period=p.period?period_(p.period):'';
  const status=p.status?enum_(p.status,['PAID','VOID','ALL'],'status'):'ALL';
  return rows_('Transactions').filter(live_).filter(r=>(!period||r.period===period)&&(status==='ALL'||r.status===status)&&[r.customerName,r.customerNumber,r.receiptNumber].join(' ').toLowerCase().includes(q)).sort((a,b)=>String(b.createdAt).localeCompare(String(a.createdAt)));
}
function listTransactions_(p) {
  const page=listPage_(filteredTransactions_(p),p);
  page.items=page.items.map(transactionSummary_); return page;
}
function printTransaction_(p,ctx) {
  const r=getTransaction_(p.id);
  if(r.status!=='PAID') fail_('CONFLICT','Transaksi batal tidak dapat dicetak sebagai bukti pembayaran.');
  const previous=rows_('AuditLogs').some(a=>a.action==='RECEIPT_PRINT_REQUESTED'&&a.entityId===r.id);
  // A browser print dialog cannot prove a physical print succeeded.
  audit_(ctx.user.id,'RECEIPT_PRINT_REQUESTED',r.id,{copy:previous});
  return {transaction:transactionView_(r),isCopy:previous,receiptNotice:'BUKTI PEMBAYARAN INTERNAL — Bukan bukti resmi PLN.'};
}
// MODULE: DASHBOARD AND REPORTS
function summarize_(records) {
  const paid=records.filter(r=>r.status==='PAID');
  return paid.reduce((a,r)=>{a.count++;a.bill+=Number(r.bill);a.adminFee+=Number(r.adminFee);a.penalty+=Number(r.penalty);a.total+=Number(r.total);return a;},{count:0,bill:0,adminFee:0,penalty:0,total:0,voidCount:records.filter(r=>r.status==='VOID').length});
}
function dashboard_(p) {
  const month=period_(p.period||monthNow_());
  const all=rows_('Transactions').filter(live_);
  const groups=new Map(),base=new Date(month+'-01T00:00:00Z');
  for(let i=5;i>=0;i--){const d=new Date(Date.UTC(base.getUTCFullYear(),base.getUTCMonth()-i,1));groups.set(d.toISOString().slice(0,7),[]);}
  all.forEach(r=>{if(groups.has(r.period))groups.get(r.period).push(r);});
  const current=groups.get(month);
  const series=Array.from(groups.entries()).map(([key,records])=>Object.assign({period:key},summarize_(records)));
  return {period:month,customers:rows_('Customers').filter(r=>live_(r)&&r.status==='ACTIVE').length,summary:summarize_(current),series,recent:current.sort((a,b)=>String(b.createdAt).localeCompare(String(a.createdAt))).slice(0,5).map(transactionSummary_)};
}
function report_(p) {
  const period=period_(p.period||monthNow_()), all=filteredTransactions_({period,status:'ALL'});
  return {period,summary:summarize_(all),page:listPage_(all.map(transactionSummary_),p)};
}
function exportReport_(p,ctx) {
  const period=period_(p.period||monthNow_()), all=filteredTransactions_({period,status:'ALL'});
  if(all.length>APP_CONFIG.maxReportRows) fail_('LIMIT_EXCEEDED','Data terlalu banyak untuk satu ekspor.');
  const columns=['No. Struk','ID Pelanggan','Nama','Periode','Tanggal Bayar','Tagihan','Biaya Admin','Denda','Total','Status','Metode'];
  const records=all.map(r=>[r.receiptNumber,r.customerNumber,r.customerName,r.period,r.paymentDate,Number(r.bill),Number(r.adminFee),Number(r.penalty),Number(r.total),r.status,r.paymentMethod]);
  auditSafe_(ctx.user.id,'REPORT_EXPORTED','',{period,count:records.length});
  // Frontend creates XLSX with explicit string cell types for text columns.
  return {filename:'ListrikPay-'+period+'.xlsx',columns,records,summary:summarize_(all),period};
}
// MODULE: PERMISSIONS AND PUBLIC API
const API_ROUTES = Object.freeze({
  'auth.login':{public:true,handler:login_},
  'auth.me':{handler:(p,c)=>userView_(c.user),passwordGate:false},
  'auth.logout':{handler:(p,c)=>{update_('Sessions',c.session,{revokedAt:now_()});auditSafe_(c.user.id,'LOGOUT','',{});return {loggedOut:true};},passwordGate:false},
  'auth.changePassword':{handler:changePassword_,limit:5,window:900000,passwordGate:false},
  'app.bootstrap':{handler:null,limit:30,passwordGate:false},
  'dashboard.get':{handler:dashboard_,limit:30},
  'customers.list':{handler:listCustomers_},
  'customers.get':{handler:p=>publicRow_(getCustomer_(p.id))},
  'customers.save':{handler:saveCustomer_,limit:30},
  'customers.status':{handler:setCustomerStatus_,limit:20},
  'transactions.list':{handler:listTransactions_},
  'transactions.get':{handler:p=>transactionView_(getTransaction_(p.id))},
  'transactions.create':{handler:createTransaction_,limit:30},
  'transactions.void':{handler:voidTransaction_,limit:15},
  'transactions.print':{handler:printTransaction_,limit:60},
  'reports.get':{handler:report_,limit:20},
  'reports.export':{handler:exportReport_,limit:5},
  'settings.get':{handler:settings_},
  'settings.save':{handler:saveSettings_,limit:15}
});
function apiRequest(action,payload,sessionToken) {
  resetRun_();
  const start=Date.now(),requestId=id_('REQ');
  const envelope=(success,data,message,code,errors)=>({success,data,message,code,errors:errors||{},timestamp:now_(),requestId,meta:{version:APP_CONFIG.version,serverMs:Date.now()-start,cache:LP_RUN.cacheEvents.length?LP_RUN.cacheEvents.join('+'):'BYPASS',cacheWarnings:LP_RUN.cacheWarnings}});
  let actor='ANONYMOUS';
  try {
    if(typeof action!=='string'||!Object.prototype.hasOwnProperty.call(API_ROUTES,action))fail_('NOT_FOUND','Aksi tidak tersedia.');
    const p=payload==null?{}:payload;
    if(typeof p!=='object'||Array.isArray(p)||JSON.stringify(p).length>60000)fail_('VALIDATION_ERROR','Permintaan tidak valid.');
    const route=API_ROUTES[action];
    const authorize=(state)=>{
      const ctx=route.public?null:(state?readAuth_(sessionToken,state):auth_(sessionToken));
      if(ctx){actor=ctx.user.id;if(bool_(ctx.user.mustChangePassword)&&route.passwordGate!==false)fail_('PASSWORD_CHANGE_REQUIRED','Ubah password terlebih dahulu.');}
      return ctx;
    };
    if(PERF.readActions.includes(action)||action==='auth.me'){
      const state=readableState_(),ctx=authorize(state);
      readRateBatch_(actor,action,route);
      const data=readDispatch_(action,p,ctx,state);
      if(!sameVersions_(state,perfState_(),['Auth',...(PERF.domains[action]||[])]))fail_('BUSY','Data baru saja berubah. Coba muat ulang.');
      return envelope(true,data,'Berhasil.','OK');
    }
    let loginState=null;
    const data=locked_(()=>{
      const ctx=authorize();
      if(ctx){rate_('api:'+actor,180,60000);if(route.limit)rate_(action+':'+actor,route.limit,route.window||60000);}
      const result=route.handler(p,ctx);
      if(action==='auth.login'&&LP_RUN.dirty)loginState=JSON.parse(JSON.stringify(LP_RUN.dirty));
      return result;
    });
    if(loginState&&action==='auth.login'){
      try{const current=perfState_();if(sameVersions_(loginState,current,['Auth']))cacheAuth_(data.sessionToken,current,data.user,data.expiresAt);}catch(e){LP_RUN.cacheWarnings++;}
    }
    return envelope(true,data,'Berhasil.','OK');
  }catch(e){
    if(e.appCode){
      if(e.appCode==='FORBIDDEN'){try{locked_(()=>auditSafe_(actor,'ACCESS_DENIED','',{action}));}catch(ignore){}}
      return envelope(false,null,e.message,e.appCode,e.fields);
    }
    logError_('API_RUNTIME',requestId,e);
    return envelope(false,null,'Terjadi gangguan. Kode referensi: '+requestId,'INTERNAL_ERROR');
  }
}
// MODULE: SETUP AND OPERATIONS CONSOLE
// Operator methods are intentionally visible in the Apps Script editor.
// They must reject anonymous web clients, even when deployed as the owner.
function operator_() {
  const active=String(Session.getActiveUser().getEmail()||'').toLowerCase();
  const effective=String(Session.getEffectiveUser().getEmail()||'').toLowerCase();
  const owner=String(props_().getProperty('OWNER_EMAIL')||'').toLowerCase();
  if(!active||!effective||active!==effective||(owner&&active!==owner)) fail_('FORBIDDEN','Hanya pemilik proyek yang dapat menjalankan fungsi ini.');
  return active;
}
function operatorResult_(name,fn) {
  operator_();
  const requestId=id_('OP'), startedAt=now_();
  try {
    const data=fn();
    const result={operation:name,requestId,startedAt,completedAt:now_(),data};
    console.log(JSON.stringify(result)); return result;
  } catch(e) {
    logError_('OPERATOR_'+name,requestId,e);
    const result={operation:name,requestId,startedAt,completedAt:now_(),status:'FAIL',message:e.appCode?e.message:'Periksa log eksekusi.',code:e.appCode||'RUNTIME_ERROR'};
    console.log(JSON.stringify(result)); return result;
  }
}
function authorization_() {
  const info=ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL);
  const required=info.getAuthorizationStatus()===ScriptApp.AuthorizationStatus.REQUIRED;
  return {status:required?'AUTHORIZATION_REQUIRED':'AUTHORIZED',authorizationRequired:required,
    requiredServices:['Google Sheets','Script Properties','Installable Triggers'],
    nextAction:required?'Jalankan setupDatabase dan setujui izin Google.':'Lanjutkan pemeriksaan database.'};
}
function requireAuthorization_() { ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL); }
function authorizeRequiredServices() {
  return operatorResult_('authorizeRequiredServices',()=>{requireAuthorization_();return authorization_();});
}
function checkAuthorizationStatus() { return operatorResult_('checkAuthorizationStatus',authorization_); }
function resolveSpreadsheet_() {
  const p=props_(), configured=p.getProperty('SPREADSHEET_ID');
  if(configured) return {spreadsheet:SpreadsheetApp.openById(configured),created:false};
  const active=SpreadsheetApp.getActiveSpreadsheet();
  const ss=active||SpreadsheetApp.create('ListrikPay Database');
  p.setProperty('SPREADSHEET_ID',ss.getId());
  return {spreadsheet:ss,created:!active};
}
function testSpreadsheetAccess() {
  return operatorResult_('testSpreadsheetAccess',()=>{const ss=getSpreadsheet_();return {status:'PASS',name:ss.getName(),sheetCount:ss.getSheets().length};});
}
function testDriveAccess() {
  return operatorResult_('testDriveAccess',()=>({status:'NOT_APPLICABLE',reason:'Aplikasi tidak memakai DriveApp. Backup dibuat melalui SpreadsheetApp.copy.'}));
}
function testExternalRequestAccess() {
  return operatorResult_('testExternalRequestAccess',()=>({status:'NOT_APPLICABLE',reason:'Tidak ada API pihak ketiga. UrlFetchApp tidak digunakan.'}));
}
function validateEnvironment_() {
  const p=props_();
  const environment=p.getProperty('ENVIRONMENT')||'production';
  const errors=[];
  if(!['production','development','test'].includes(environment)) errors.push('ENVIRONMENT harus production, development atau test.');
  if(!p.getProperty('SPREADSHEET_ID')) errors.push('SPREADSHEET_ID belum tersedia.');
  if(!p.getProperty('PASSWORD_PEPPER')) errors.push('PASSWORD_PEPPER belum tersedia.');
  if(!p.getProperty('OWNER_EMAIL')) errors.push('OWNER_EMAIL belum tersedia.');
  return {status:errors.length?'FAIL':'PASS',environment,errors};
}
function validateEnvironment() { return operatorResult_('validateEnvironment',validateEnvironment_); }
// MODULE: SCHEMA AND MIGRATIONS
function inspectHeaders_(sh) {
  const headers=headers_(sh), normalized=headers.map(h=>h.trim().toLowerCase());
  if(normalized.some(h=>!h)||new Set(normalized).size!==normalized.length) fail_('SCHEMA_ERROR','Header kosong atau duplikat ditemukan di '+sh.getName()+'.');
  return headers;
}
function applySchema_(ss,report) {
  ['Customers','Transactions','Settings','Users','Sessions'].forEach(beginDataMutation_);LP_RUN.sheets={};LP_RUN.rows={};LP_RUN.headers={};
  // Preflight all existing application sheets before modifying any of them.
  Object.keys(SCHEMA_REGISTRY).forEach(name=>{
    const sh=ss.getSheetByName(name);
    if(sh&&sh.getLastRow()>0) {
      const h=inspectHeaders_(sh), expected=SCHEMA_REGISTRY[name].headers;
      if(!h.some(k=>expected.includes(k))) fail_('SCHEMA_ERROR','Sheet '+name+' sudah berisi struktur lain. Gunakan database khusus ListrikPay.');
      const mismatch=h.find(k=>!expected.includes(k)&&expected.some(v=>v.toLowerCase()===k.trim().toLowerCase()));
      if(mismatch) fail_('SCHEMA_ERROR','Periksa kapitalisasi header pada '+name+'.');
    }
  });
  Object.keys(SCHEMA_REGISTRY).forEach(name=>{
    const def=SCHEMA_REGISTRY[name];
    let sh=ss.getSheetByName(name);
    if(!sh){sh=ss.insertSheet(name);report.createdSheets.push(name);}else report.existingSheets.push(name);
    let h=headers_(sh);
    const missing=def.headers.filter(k=>!h.includes(k));
    if(missing.length){
      ensureGrid_(sh,1,h.length+missing.length);
      sh.getRange(1,h.length+1,1,missing.length).setValues([missing]);
      report.addedColumns.push({sheet:name,columns:missing}); h=h.concat(missing);
    }
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,h.length).setFontWeight('bold').setBackground('#6537AC').setFontColor('#FFFFFF');
    // Only add an informational protection; script owner remains able to write.
    const protections=sh.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    if(!protections.some(p=>p.getDescription()==='ListrikPay system header')) sh.getRange(1,1,1,h.length).protect().setDescription('ListrikPay system header').setWarningOnly(true);
    h.forEach((k,i)=>{if(def.headers.includes(k)) sh.setColumnWidth(i+1,k==='name'||k==='customerName'?200:k==='templateSnapshot'||k==='detail'?300:145);});
  });
}
function validateDatabaseSchema_() {
  const ss=getSpreadsheet_(), issues=[];
  Object.keys(SCHEMA_REGISTRY).forEach(name=>{
    const sh=ss.getSheetByName(name);
    if(!sh){issues.push({sheet:name,error:'Sheet hilang'});return;}
    try {
      const h=inspectHeaders_(sh);
      SCHEMA_REGISTRY[name].headers.filter(k=>!h.includes(k)).forEach(k=>issues.push({sheet:name,error:'Kolom hilang: '+k}));
      if(h.includes(SCHEMA_REGISTRY[name].key)) {
        const key=SCHEMA_REGISTRY[name].key, records=rows_(name), ids=new Set();
        records.forEach(r=>{const v=String(r[key]);if(ids.has(v))issues.push({sheet:name,error:'Primary key duplikat'});ids.add(v);});
      }
    }catch(e){issues.push({sheet:name,error:'Header tidak valid'});}
  });
  return {status:issues.length?'FAIL':'PASS',issues,sheetCount:Object.keys(SCHEMA_REGISTRY).length};
}
function validateDatabaseSchema() { return operatorResult_('validateDatabaseSchema',validateDatabaseSchema_); }
function migrate_(report) {
  const p=props_(), stored=p.getProperty('SCHEMA_VERSION');
  if(stored&&Number(stored)>Number(APP_CONFIG.schemaVersion)) fail_('SCHEMA_ERROR','Versi database lebih baru dari kode.');
  if(stored!==APP_CONFIG.schemaVersion) {
    const key='MIG-V'+APP_CONFIG.schemaVersion;
    if(!find_('MigrationJournal',key)) insert_('MigrationJournal',{id:key,version:APP_CONFIG.schemaVersion,detail:JSON.stringify(report.addedColumns),createdAt:now_()});
    p.setProperty('SCHEMA_VERSION',APP_CONFIG.schemaVersion); report.migrationsApplied.push(APP_CONFIG.schemaVersion);
  } else report.migrationsSkipped.push(APP_CONFIG.schemaVersion);
}
function migrationReport_() { return {createdSheets:[],existingSheets:[],addedColumns:[],migrationsApplied:[],migrationsSkipped:[]}; }
function migrateDatabase() {
  return operatorResult_('migrateDatabase',()=>locked_(()=>{const r=migrationReport_();applySchema_(getSpreadsheet_(),r);migrate_(r);auditSafe_('OPERATOR','SCHEMA_MIGRATION','',r);return Object.assign(r,{validation:validateDatabaseSchema_()});}));
}
function repairDatabaseSchema() { return migrateDatabase(); }
function seedSettings_() {
  const existing=new Set(rows_('Settings').map(r=>r.key));
  const missing=Object.keys(DEFAULT_SETTINGS).filter(k=>!existing.has(k));
  insertBatch_('Settings',missing.map(key=>({key,value:JSON.stringify(DEFAULT_SETTINGS[key]),updatedAt:now_(),updatedBy:'SYSTEM'})));
  return missing.length;
}
function bootstrapAdmin_() {
  const p=props_(), users=rows_('Users');
  // A one-time, explicitly confirmed owner operation; never reset on ordinary setup.
  const temporary=p.getProperty('ADMIN_TEMP_PASSWORD');
  const confirmed=p.getProperty('CONFIRM_ADMIN_LOGIN_RESET')==='YES';
  if(temporary!==null || confirmed) {
    if(!confirmed || typeof temporary!=='string' || temporary.length<6 || temporary.length>128 || !/[a-zA-Z]/.test(temporary) || !/[0-9]/.test(temporary)) {
      fail_('CONFIGURATION_REQUIRED','Isi ADMIN_TEMP_PASSWORD (minimal 6 karakter, huruf dan angka) dan CONFIRM_ADMIN_LOGIN_RESET=YES.');
    }
    const admins=users.filter(u=>u.role==='ADMIN'&&bool_(u.active));
    if(admins.length>1 || (!admins.length && users.length)) fail_('CONFIGURATION_REQUIRED','Akun admin tidak tunggal. Gunakan resetAdminPassword untuk akun yang tepat.');
    const existing=admins[0];
    const salt=Utilities.getUuid();
    const hash=passwordHash_(temporary,salt);
    const accountId=existing?existing.id:id_('USR');
    const accountEmail=existing?String(existing.email).toLowerCase():email_(p.getProperty('OWNER_EMAIL'));
    if(existing) {
      update_('Users',existing,{passwordSalt:salt,passwordHash:hash,mustChangePassword:true,failedAttempts:0,lockedUntil:'',updatedAt:now_()});
      revokeUserSessions_(accountId);
    } else {
      insert_('Users',{id:accountId,email:accountEmail,name:'Administrator',role:'ADMIN',passwordSalt:salt,passwordHash:hash,active:true,mustChangePassword:true,failedAttempts:0,lockedUntil:'',createdAt:now_(),updatedAt:now_(),dataOrigin:'LIVE'});
    }
    removeRows_('RateLimits',r=>r.key==='login:'+digest_(accountEmail)||r.key==='login:'+digest_('admin'));
    p.setProperty('ADMIN_LOGIN_USER_ID',accountId);
    ['ADMIN_TEMP_PASSWORD','CONFIRM_ADMIN_LOGIN_RESET','INITIAL_ADMIN_PASSWORD'].forEach(k=>p.deleteProperty(k));
    auditSafe_('OPERATOR',existing?'ADMIN_PASSWORD_RESET':'INITIAL_ADMIN_CREATED',accountId,{username:'admin'});
    return {status:existing?'RESET':'CREATED',username:'admin',mustChangePassword:true};
  }
  if(users.some(u=>u.role==='ADMIN'&&bool_(u.active))) {p.deleteProperty('INITIAL_ADMIN_PASSWORD');return {status:'EXISTS'};}
  if(users.length) fail_('CONFIGURATION_REQUIRED','Tidak ada admin aktif. Periksa akun dengan pemilik database.');
  const email=p.getProperty('INITIAL_ADMIN_EMAIL'), raw=p.getProperty('INITIAL_ADMIN_PASSWORD');
  if(!email||!raw) fail_('CONFIGURATION_REQUIRED','Tambahkan INITIAL_ADMIN_EMAIL dan INITIAL_ADMIN_PASSWORD di Script Properties terlebih dahulu.');
  const salt=Utilities.getUuid(), password=passwordInput_(raw);
  insert_('Users',{id:id_('USR'),email:email_(email),name:'Administrator',role:'ADMIN',passwordSalt:salt,passwordHash:passwordHash_(password,salt),active:true,mustChangePassword:true,failedAttempts:0,lockedUntil:'',createdAt:now_(),updatedAt:now_(),dataOrigin:'LIVE'});
  p.deleteProperty('INITIAL_ADMIN_PASSWORD');
  auditSafe_('OPERATOR','INITIAL_ADMIN_CREATED','',{});
  return {status:'CREATED',mustChangePassword:true};
}
// MODULE: PERMANENT OPTIONAL SEEDER
// Production is clean by default; demo records never appear in live API or receipts.
function seedPolicy_() {
  const p=props_(), env=p.getProperty('ENVIRONMENT')||'production';
  const enabled=p.getProperty('ENABLE_DATABASE_SEEDER')==='true';
  return {enabled:enabled&&['development','test'].includes(env),environment:env,target:APP_CONFIG.seedTarget,version:'1'};
}
function seedCustomer_(i) {
  const names=['Contoh Melati','Contoh Kenanga','Contoh Mawar','Contoh Anggrek','Contoh Dahlia','Contoh Teratai','Contoh Kamboja','Contoh Cempaka','Contoh Flamboyan','Contoh Nusa'];
  return {id:'DEMO-CUS-'+(i+1),customerNumber:'DEMO-'+String(i+1).padStart(3,'0'),name:names[i],meterNumber:'',tariff:'R1',power:[450,900,1300,2200][i%4],address:'',phone:'',status:'ACTIVE',createdAt:now_(),updatedAt:now_(),createdBy:'SYSTEM_SEEDER',dataOrigin:'DEMO ONLY'};
}
function seedTransaction_(i) {
  const customer=find_('Customers','DEMO-CUS-'+(i+1));
  if(!customer||live_(customer)) fail_('SEED_ERROR','Pelanggan demo tidak ditemukan.');
  const bill=85000+i*13500, fee=2500;
  return {id:'DEMO-TRX-'+(i+1),receiptNumber:'DEMO-NOT-A-RECEIPT-'+(i+1),customerId:customer.id,customerNumber:customer.customerNumber,customerName:customer.name,tariff:customer.tariff,power:customer.power,period:monthNow_(),bill,adminFee:fee,penalty:0,total:bill+fee,status:'PAID',paymentDate:dateNow_(),paymentMethod:'CASH',externalReference:'',notes:'DEMO ONLY — tidak ada pembayaran nyata',templateSnapshot:JSON.stringify(DEFAULT_SETTINGS),createdAt:now_(),updatedAt:now_(),createdBy:'SYSTEM_SEEDER',voidReason:'',replacementOf:'',requestKey:'DEMO-REQUEST-'+(i+1),dataOrigin:'DEMO ONLY'};
}
function seedPlan_() {
  return {policy:seedPolicy_(),seedable:SEED_REGISTRY.map(r=>({sheet:r.sheet,target:r.target,dependsOn:r.dependsOn})),excluded:Object.keys(SCHEMA_REGISTRY).filter(k=>!SEED_REGISTRY.some(r=>r.sheet===k)),reason:'Hanya pelanggan dan transaksi contoh. Tidak membuat akun admin tambahan atau sesi palsu.'};
}
function previewSeedPlan() { return operatorResult_('previewSeedPlan',seedPlan_); }
function validateSeedData_() {
  const customers=rows_('Customers'), tx=rows_('Transactions'), errors=[];
  const ids=new Set(); const numbers=new Set();
  customers.forEach(r=>{if(ids.has(r.id)||numbers.has(String(r.customerNumber))) errors.push('ID pelanggan duplikat');ids.add(r.id);numbers.add(String(r.customerNumber));if(!['ACTIVE','ARCHIVED'].includes(r.status)) errors.push('Status pelanggan tidak valid');});
  const txIds=new Set(), receipts=new Set(), paidKeys=new Set();
  tx.forEach(r=>{
    if(txIds.has(r.id)||receipts.has(r.receiptNumber)) errors.push('ID transaksi duplikat');
    txIds.add(r.id); receipts.add(r.receiptNumber);
    const parent=customers.find(c=>c.id===r.customerId);
    if(!parent||live_(parent)!==live_(r)) errors.push('Relasi pelanggan tidak valid');
    if(!['PAID','VOID'].includes(r.status)||!/^20\d{2}-(0[1-9]|1[0-2])$/.test(String(r.period))) errors.push('Status/periode transaksi tidak valid');
    const parts=[r.bill,r.adminFee,r.penalty,r.total].map(Number);
    if(parts.some(n=>!Number.isSafeInteger(n)||n<0)||parts[0]+parts[1]+parts[2]!==parts[3]) errors.push('Total transaksi tidak valid');
    if(r.status==='PAID'){const k=r.customerId+'|'+r.period;if(paidKeys.has(k))errors.push('Pembayaran ganda');paidKeys.add(k);}
  });
  return {status:errors.length?'FAIL':'PASS',errors:errors.slice(0,100),errorCount:errors.length,demoCustomers:customers.filter(r=>!live_(r)).length,demoTransactions:tx.filter(r=>!live_(r)).length};
}
function validateSeedData() { return operatorResult_('validateSeedData',validateSeedData_); }
function seedInitialData_() {
  const plan=seedPlan_();
  if(!plan.policy.enabled) return {status:'DISABLED',plan,summary:[]};
  const summary=[];
  SEED_REGISTRY.slice().sort((a,b)=>a.order-b.order).forEach(def=>{
    const rows=rows_(def.sheet), existing=new Map(rows.map(r=>[r.id,r]));
    const pending=[];
    for(let i=0;i<def.target;i++) {
      const candidate=def.factory(i), prior=existing.get(candidate.id);
      if(prior&&live_(prior)) fail_('SEED_ERROR','ID contoh bertabrakan dengan data asli.');
      if(!prior) pending.push(candidate);
    }
    insertBatch_(def.sheet,pending);
    summary.push({sheet:def.sheet,targetRows:def.target,existingDemoRows:rows.filter(r=>!live_(r)).length,insertedRows:pending.length,status:'COMPLETED'});
  });
  const validation=validateSeedData_();
  insert_('SeedJournal',{id:id_('SED'),version:plan.policy.version,detail:JSON.stringify(summary),createdAt:now_()});
  if(validation.status!=='PASS') fail_('SEED_ERROR','Validasi data contoh gagal.');
  return {status:'COMPLETED',plan,summary,validation};
}
function seedInitialData() { return operatorResult_('seedInitialData',()=>locked_(seedInitialData_)); }
function backup_() {
  const ss=getSpreadsheet_();
  const copy=ss.copy('ListrikPay Backup '+Utilities.formatDate(new Date(),APP_CONFIG.timezone,'yyyyMMdd-HHmmss'));
  // Backups must not be used to authenticate with old sessions.
  const sessions=copy.getSheetByName('Sessions');
  if(sessions&&sessions.getLastRow()>1) sessions.getRange(2,1,sessions.getLastRow()-1,sessions.getLastColumn()).clearContent();
  auditSafe_('OPERATOR','DATABASE_BACKUP','',{});
  return {status:'PASS',name:copy.getName(),url:copy.getUrl(),warning:'Simpan backup secara privat; berisi data pelanggan dan hash password.'};
}
function backupDatabase() { return operatorResult_('backupDatabase',()=>locked_(backup_)); }
function clearDemoData_() {
  const demoIds=new Set(rows_('Customers').filter(r=>!live_(r)).map(r=>r.id));
  if(rows_('Transactions').some(r=>live_(r)&&demoIds.has(r.customerId))) fail_('CONFLICT','Data asli masih merujuk pelanggan demo.');
  const transactions=removeRows_('Transactions',r=>!live_(r));
  const customers=removeRows_('Customers',r=>!live_(r));
  auditSafe_('OPERATOR','DEMO_CLEARED','',{customers,transactions}); return {customers,transactions};
}
function clearDemoData() {
  return operatorResult_('clearDemoData',()=>locked_(()=>{
    const p=props_();if(p.getProperty('CONFIRM_CLEAR_DEMO_DATA')!=='YES') fail_('FORBIDDEN','Atur CONFIRM_CLEAR_DEMO_DATA=YES untuk konfirmasi.');
    p.deleteProperty('CONFIRM_CLEAR_DEMO_DATA');backup_();return clearDemoData_();
  }));
}
function reseedDemoData() {
  return operatorResult_('reseedDemoData',()=>locked_(()=>{
    const p=props_();if(p.getProperty('CONFIRM_RESEED_DEMO_DATA')!=='YES'||!seedPolicy_().enabled) fail_('FORBIDDEN','Seeder harus aktif dan CONFIRM_RESEED_DEMO_DATA=YES.');
    p.deleteProperty('CONFIRM_RESEED_DEMO_DATA');backup_();clearDemoData_();return seedInitialData_();
  }));
}
// MODULE: MAINTENANCE AND TRIGGERS
function cleanup_() {
  const now=Date.now();
  const sessions=removeRows_('Sessions',r=>r.revokedAt||!Number.isFinite(Date.parse(r.expiresAt))||Date.parse(r.expiresAt)<=now);
  const rates=removeRows_('RateLimits',r=>!Number.isFinite(Number(r.windowStart))||now-Number(r.windowStart)>86400000);
  return {sessionsRemoved:sessions,rateLimitsRemoved:rates};
}
function cleanupExpiredSessions() { return operatorResult_('cleanupExpiredSessions',()=>locked_(cleanup_)); }
// Private handler cannot be invoked by google.script.run.
function scheduledCleanup_(event) {
  if(!event||!event.triggerUid) return;
  if(String(event.triggerUid)!==props_().getProperty('CLEANUP_TRIGGER_ID')) return;
  locked_(cleanup_);
}
function installTriggers_() {
  const existing=ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='scheduledCleanup_');
  const trigger=existing[0]||ScriptApp.newTrigger('scheduledCleanup_').timeBased().everyDays(1).create();
  existing.slice(1).forEach(t=>ScriptApp.deleteTrigger(t));
  props_().setProperty('CLEANUP_TRIGGER_ID',trigger.getUniqueId());
  return {status:'PASS',installed:existing.length?0:1,duplicatesRemoved:Math.max(0,existing.length-1)};
}
function installAppTriggers() { return operatorResult_('installAppTriggers',()=>locked_(installTriggers_)); }
function removeAppTriggers() {
  return operatorResult_('removeAppTriggers',()=>locked_(()=>{
    const p=props_();if(p.getProperty('CONFIRM_REMOVE_TRIGGERS')!=='YES')fail_('FORBIDDEN','Atur CONFIRM_REMOVE_TRIGGERS=YES untuk konfirmasi.');
    p.deleteProperty('CONFIRM_REMOVE_TRIGGERS');
    const targets=ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='scheduledCleanup_');targets.forEach(t=>ScriptApp.deleteTrigger(t));p.deleteProperty('CLEANUP_TRIGGER_ID');return {removed:targets.length};
  }));
}
// MODULE: HEALTH CHECK AND INSTALLATION
function healthCheck_() {
  const schema=validateDatabaseSchema_(), environment=validateEnvironment_();
  const users=rows_('Users');
  const activeAdmins=users.filter(r=>bool_(r.active)&&r.role==='ADMIN').length;
  const integrity=validateSeedData_();
  return {status:schema.status==='PASS'&&environment.status==='PASS'&&activeAdmins>0&&integrity.status==='PASS'?'PASS':'FAIL',schema,environment,activeAdmins,integrity};
}
function healthCheck() { return operatorResult_('healthCheck',healthCheck_); }
function setupDatabase() {
  const owner=operator_(), requestId=id_('SETUP'), startedAt=now_();
  const r=Object.assign(migrationReport_(),{requestId,startedAt,authorizationReport:null,databaseCreated:false,seedSummary:null,triggersInstalled:null,warnings:[],errors:[],overallStatus:'FAILED'});
  try {
    requireAuthorization_();
    r.authorizationReport=authorization_();
    if(r.authorizationReport.authorizationRequired) fail_('AUTHORIZATION_REQUIRED','Setujui izin Google terlebih dahulu.');
    locked_(()=>{
      const p=props_();
      if(!p.getProperty('OWNER_EMAIL')) p.setProperty('OWNER_EMAIL',owner);
      if(!p.getProperty('ENVIRONMENT')) p.setProperty('ENVIRONMENT','production');
      if(!p.getProperty('PASSWORD_PEPPER')) p.setProperty('PASSWORD_PEPPER',Utilities.getUuid()+Utilities.getUuid()+Utilities.getUuid());
      const resolved=resolveSpreadsheet_(), ss=resolved.spreadsheet;
      r.databaseCreated=resolved.created;
      const env=validateEnvironment_();if(env.status!=='PASS') fail_('CONFIGURATION_REQUIRED',env.errors.join(' '));
      // Only a dedicated ListrikPay database should be selected.
      ss.setSpreadsheetTimeZone(APP_CONFIG.timezone);
      applySchema_(ss,r);
      migrate_(r);
      r.settingsInserted=seedSettings_();
      r.admin=bootstrapAdmin_();
      r.seedSummary=seedInitialData_();
      r.seedValidation=validateSeedData_();
      if(r.seedValidation.status!=='PASS') fail_('SCHEMA_ERROR','Validasi data gagal.');
      try {r.triggersInstalled=installTriggers_();}catch(e){r.warnings.push('Trigger pembersihan belum terpasang.');logError_('TRIGGER_INSTALL',requestId,e);}
      r.cleanup=cleanup_();
      r.validationSummary=validateDatabaseSchema_();
      r.health=healthCheck_();
      if(r.validationSummary.status!=='PASS'||r.health.status!=='PASS') fail_('SCHEMA_ERROR','Pemeriksaan kesehatan database gagal.');
      audit_('OPERATOR','DATABASE_SETUP','',{requestId,createdSheets:r.createdSheets,addedColumns:r.addedColumns});
      SpreadsheetApp.flush();
      r.overallStatus=r.warnings.length?'SUCCESS_WITH_WARNINGS':'SUCCESS';
    });
  }catch(e){
    r.overallStatus=['AUTHORIZATION_REQUIRED','CONFIGURATION_REQUIRED'].includes(e.appCode)?e.appCode:'FAILED';
    r.errors.push(e.appCode?e.message:'Setup gagal. Periksa log dengan kode '+requestId);logError_('SETUP',requestId,e);
  }finally{
    r.completedAt=now_();r.durationMs=Date.parse(r.completedAt)-Date.parse(startedAt);
    props_().setProperty('LAST_SETUP_STATUS',r.overallStatus);console.log(JSON.stringify(r));
  }
  // The execution log already contains the complete result. Do not block on a modal alert.
  return r;
}
function checkDeploymentReadiness() {
  return operatorResult_('checkDeploymentReadiness',()=>{
    let indexFileFound='FAIL', spreadsheetConfigured='FAIL', schemaValidated='FAIL', health='FAIL';
    try{HtmlService.createHtmlOutputFromFile(APP_CONFIG.template);indexFileFound='PASS';}catch(e){}
    try{getSpreadsheet_();spreadsheetConfigured='PASS';schemaValidated=validateDatabaseSchema_().status;health=healthCheck_().status;}catch(e){}
    const authorizationStatus=authorization_(),lastSetupStatus=props_().getProperty('LAST_SETUP_STATUS')||'NOT_RUN';
    return {indexFileFound,spreadsheetConfigured,schemaValidated,health,lastSetupStatus,authorizationStatus,
      deploymentVersionHint:'Setelah perubahan source, buat New version di Manage deployments.',
      overallReady:[indexFileFound,spreadsheetConfigured,schemaValidated,health].every(x=>x==='PASS')&&['SUCCESS','SUCCESS_WITH_WARNINGS'].includes(lastSetupStatus)&&!authorizationStatus.authorizationRequired};
  });
}
function resetAdminPassword() {
  return operatorResult_('resetAdminPassword',()=>locked_(()=>{
    const p=props_();
    if(p.getProperty('CONFIRM_RESET_ADMIN_PASSWORD')!=='YES') fail_('FORBIDDEN','Atur CONFIRM_RESET_ADMIN_PASSWORD=YES untuk konfirmasi.');
    const email=email_(p.getProperty('RESET_ADMIN_EMAIL'));
    const password=passwordInput_(p.getProperty('RESET_ADMIN_PASSWORD'));
    const user=rows_('Users').find(r=>r.email===email&&r.role==='ADMIN'&&bool_(r.active));
    if(!user) fail_('NOT_FOUND','Administrator aktif tidak ditemukan.');
    const salt=Utilities.getUuid();
    update_('Users',user,{passwordSalt:salt,passwordHash:passwordHash_(password,salt),mustChangePassword:true,failedAttempts:0,lockedUntil:'',updatedAt:now_()});
    revokeUserSessions_(user.id);
    p.deleteProperty('RESET_ADMIN_PASSWORD');
    p.deleteProperty('RESET_ADMIN_EMAIL');
    p.deleteProperty('CONFIRM_RESET_ADMIN_PASSWORD');
    auditSafe_('OPERATOR','ADMIN_PASSWORD_RESET',user.id,{});
    return {status:'PASS',mustChangePassword:true};
  }));
}
function onOpen() {
  // The simple trigger only adds a menu; each target performs its own owner check.
  try {SpreadsheetApp.getUi().createMenu('ListrikPay Setup')
    .addItem('Setup database','setupDatabase')
    .addItem('Periksa otorisasi','checkAuthorizationStatus')
    .addItem('Validasi struktur','validateDatabaseSchema')
    .addItem('Health check','healthCheck')
    .addItem('Backup database','backupDatabase')
    .addItem('Periksa deployment','checkDeploymentReadiness').addToUi();}catch(ignore){}
}

// MODULE: OWNER-ONLY ADMIN LOGIN RECOVERY
// Use Script Properties; never put a password into public source.
function resetAdminLogin() {
  resetRun_();
  return operatorResult_('resetAdminLogin',()=>locked_(()=>{
    const p=props_();
    if(p.getProperty('CONFIRM_ADMIN_LOGIN_RESET')!=='YES'||!p.getProperty('ADMIN_TEMP_PASSWORD')) {
      fail_('CONFIGURATION_REQUIRED','Isi ADMIN_TEMP_PASSWORD dan CONFIRM_ADMIN_LOGIN_RESET=YES di Script Properties.');
    }
    const admins=rows_('Users').filter(u=>u.role==='ADMIN'&&bool_(u.active));
    if(admins.length!==1)fail_('CONFIGURATION_REQUIRED','Reset memerlukan tepat satu akun admin aktif.');
    const result=bootstrapAdmin_();
    if(result.status!=='RESET')fail_('INTERNAL_ERROR','Reset akun belum berhasil.');
    return result;
  }));
}
