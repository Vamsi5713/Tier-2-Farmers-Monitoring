const ADMINS=['9515851214','9550698843'];
const F=['d','m','v','id','name','phone','remarks','approval','bags','enrollment','sourceDate','tier','type','subType','key'];
const C=['d','m','v','mobile','role'];
const B=['key','status','id','date','remarks','mobile','time','enrollment'];
const A=['d','m','v','total','original','system','invalid','done','pending','approval','dates','process','unable','mistake','inprog','pendApp','orig_approved','orig_rejected','orig_pending','orig_other','sys_generated','sys_notreg','no_id_other','nonowner','reported_done','reported_excluded','field_target','field_updated','field_nonowner','nonowner_conflict','rej_init','rej_nonowner'];
const I=['d','m','v','start','end'];
const HEAD={Overview_Areas:A,Area_Index:I,Farmer_Master:F,RSK_Contacts:C,Farmer_Feedback:B,Feedback_History:B,Activity_Log:['time','mobile','action','details'],Upload_History:['time','mobile','type','count']};
// Run once in a standalone Apps Script project, or a script bound to an empty sheet.
function setup_(){let p=PropertiesService.getScriptProperties(), id=p.getProperty('DB_ID');let ss=id?SpreadsheetApp.openById(id):SpreadsheetApp.getActiveSpreadsheet()||SpreadsheetApp.create('Tier-2 Farmer Monitoring Database');p.setProperty('DB_ID',ss.getId());Object.keys(HEAD).forEach(n=>{let s=ss.getSheetByName(n)||ss.insertSheet(n);trimCols_(s,HEAD[n].length);if(!s.getLastRow()){s.getRange(1,1,1,HEAD[n].length).setValues([HEAD[n]]);s.setFrozenRows(1);}});p.setProperty('OVERVIEW_DIRTY','1');Logger.log(ss.getUrl());return ss.getUrl()}
function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('Tier-2 Farmer Monitoring');}
function ss_(){if(SS_)return SS_;let id=PropertiesService.getScriptProperties().getProperty('DB_ID');if(!id)throw Error('Run setup_ once in Apps Script');return SS_=SpreadsheetApp.openById(id)}
function sheet_(n){let s=ss_().getSheetByName(n);if(!s)throw Error('Missing sheet '+n);if((n==='Farmer_Feedback'||n==='Feedback_History')&&s.getMaxColumns()<B.length){trimCols_(s,B.length);s.getRange(1,1,1,B.length).setValues([B])}return s}
function read_(n,h){let s=sheet_(n),count=s.getLastRow()-1;if(count<1)return [];return s.getRange(2,1,count,h.length).getDisplayValues().map(a=>Object.fromEntries(h.map((k,i)=>[k,a[i]])))}
function clean_(v){let s=String(v??'');return /^[=+\-@]/.test(s)?"'"+s:s}
function trimCols_(s,n){let max=s.getMaxColumns();if(max>n)s.deleteColumns(n+1,max-n);else if(max<n)s.insertColumnsAfter(max,n-max)}
function write_(s,h,rows,start){if(!rows.length)return;let end=start+rows.length-1;if(s.getMaxRows()<end)s.insertRowsAfter(s.getMaxRows(),end-s.getMaxRows());let r=s.getRange(start,1,rows.length,h.length);r.setNumberFormat('@');r.setValues(rows.map(o=>h.map(k=>clean_(o[k]))))}
function append_(n,h,rows){let s=sheet_(n);write_(s,h,rows,s.getLastRow()+1)}
function lock_(fn){let l=LockService.getScriptLock();l.waitLock(30000);try{return fn()}finally{l.releaseLock()}}
function norm_(v){return String(v??'').trim().toLowerCase().replace(/[^\p{L}\p{N}]/gu,'')}
function loc_(r){return [r.d,r.m,r.v].map(norm_).join('|')}
function contacts_(){return read_('RSK_Contacts',C)}
// ---- Speed layer: gzip+chunked CacheService (versioned) ----
let PROPS_=null,SS_=null;
function prop_(k){if(!PROPS_)PROPS_=PropertiesService.getScriptProperties().getProperties();return PROPS_[k]||null}
function setProp_(k,v){PropertiesService.getScriptProperties().setProperty(k,v);if(PROPS_)PROPS_[k]=v}
function ver_(){return prop_('DATAVER')||'0'}
function fbVer_(){return prop_('FBVER')||'0'}
function stamp_(){return ver_()+':'+fbVer_()}
function bump_(){setProp_('DATAVER',String(Date.now()))}
function zb64_(o){return Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(o))).getBytes())}
function unz_(b){return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b),'application/gzip')).getDataAsString('UTF-8'))}
function czPut_(key,b,ttl){const c=CacheService.getScriptCache(),n=Math.ceil(b.length/90000),m={};for(let i=0;i<n;i++)m[key+':'+i]=b.slice(i*90000,(i+1)*90000);m[key+':n']=String(n);c.putAll(m,ttl||21600)}
function czGet_(key){const c=CacheService.getScriptCache(),n=Number(c.get(key+':n')||0);if(!n)return null;const ks=[];for(let i=0;i<n;i++)ks.push(key+':'+i);const m=c.getAll(ks);let s='';for(const k of ks){if(!m[k])return null;s+=m[k]}return s}
function cget_(key){const b=czGet_(key);if(!b)return null;try{return unz_(b)}catch(e){return null}}
function cput_(key,o,ttl){czPut_(key,zb64_(o),ttl)}
function areaIndex_(){const k='ai:'+ver_();let v=cget_(k);if(!v){v=read_('Area_Index',I);try{cput_(k,v)}catch(e){}}return v}
function packRow_(a){const cut=Utilities.formatDate(new Date(Date.now()-45*864e5),'Asia/Kolkata','yyyy-MM-dd');return A.map(k=>{if(k==='dates'){const o={};for(const d in a.dates)if(d>=cut)o[d]=a.dates[d];return o}return a[k]})}
function pack_(rows){return {keys:A,rows:rows.map(packRow_)}}
// Last good overview is kept separately so users never wait for a rebuild.
function keepLast_(b){try{czPut_('ovlast',b);CacheService.getScriptCache().put('ovlast:stamp',stamp_(),21600)}catch(e){}}
function ovB64_(){ready_();let b=czGet_('ov19:'+ver_());if(b)return b;const l=LockService.getScriptLock();if(!l.tryLock(3000)){const old=czGet_('ovlast');if(old)return old;l.waitLock(25000)}try{PROPS_=null;b=czGet_('ov19:'+ver_());if(b)return b;b=zb64_(pack_(read_('Overview_Areas',A).map(decodeArea_)));try{czPut_('ov19:'+ver_(),b)}catch(e){}keepLast_(b);return b}finally{l.releaseLock()}}
function ovPack_(){return unz_(ovB64_())}
function patchOv_(a){const k='ov19:'+ver_(),b=czGet_(k);if(!b)return;const pk=unz_(b),i=pk.rows.findIndex(r=>r[0]===a.d&&r[1]===a.m&&r[2]===a.v);if(i<0){bump_();return}pk.rows[i]=packRow_(a);try{const z=zb64_(pk);czPut_(k,z);keepLast_(z)}catch(e){bump_()}}
function warmCache(){ovB64_();areaIndex_();contactsCached_();feedbackCached_()}
// Run installWarmTrigger once: keeps the cache warm so nobody waits for Google Sheets.
function installWarmTrigger(){ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='warmCache').forEach(t=>ScriptApp.deleteTrigger(t));ScriptApp.newTrigger('warmCache').timeBased().everyMinutes(5).create()}
// MAO (mandal officer) contacts have no village: access covers every village of their mandal (district match tolerates 'Y.S.R.' vs 'Y.S.R. Kadapa'). DAO/ADA stay blocked.
function sameDist_(a,b){a=norm_(a);b=norm_(b);return a===b||([a,b].every(x=>['ysr','ysrkadapa'].includes(x)))}
// Resolve numbered RSK names against actual farmer villages in the same district and mandal.
// Prefer an exact village match; only then remove a trailing numeric RSK suffix.
function rskAreas_(c,areas){
  const local=areas.filter(r=>sameDist_(c.d,r.d)&&norm_(c.m)===norm_(r.m));
  const name=norm_(c.v),base=name.replace(/\d+$/,'');
  const exact=local.filter(r=>norm_(r.v)===name);
  if(exact.length)return exact;
  return base&&base!==name?local.filter(r=>norm_(r.v)===base):[];
}
function contactsCached_(){const k='ct:'+ver_();let v=cget_(k);if(!v){v=contacts_();try{cput_(k,v)}catch(e){}}return v}
function assigned_(mobile){return assignedRaw_(mobile)}
function assignedRaw_(mobile){
  const cs=contactsCached_().filter(c=>c.mobile===mobile&&!/^(dao|ada)$/i.test(c.role));
  if(!cs.length)return [];
  const areas=areaIndex_(),out=new Map();
  for(const c of cs){
    const mao=/^mao$/i.test(c.role);
    const matches=mao?areas.filter(r=>sameDist_(c.d,r.d)&&norm_(c.m)===norm_(r.m)):rskAreas_(c,areas);
    for(const r of matches){const k=loc_(r);if(!out.has(k)||mao)out.set(k,{...c,d:r.d,m:r.m,v:r.v,rskName:mao?'':c.v});}
    // Preserve login for unmapped contacts, but their unmatched names grant no additional village access.
    if(!matches.length&&!mao&&!out.has(loc_(c)))out.set(loc_(c),{...c,rskName:c.v});
  }
  return [...out.values()];
}
function secret_(){let s=prop_('TOKEN_SECRET');if(s)return s;return lock_(()=>{PROPS_=null;let x=prop_('TOKEN_SECRET');if(!x){x=Utilities.getUuid()+Utilities.getUuid();setProp_('TOKEN_SECRET',x)}return x})}
function sign_(t){return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(t,secret_()))}
function newToken_(mobile){const t=mobile+'.'+(Date.now()+216e5);return t+'.'+sign_(t)}
function session_(token){const p=String(token||'').split('.');return p.length===3&&Number(p[1])>Date.now()&&sign_(p[0]+'.'+p[1])===p[2]?p[0]:null}
function auth_(token,admin){let mobile=session_(token);if(!mobile)throw Error('Login expired; login again');let isAdmin=ADMINS.includes(mobile),assigned=isAdmin?[]:assigned_(mobile);if(admin&&!isAdmin||!isAdmin&&!assigned.length)throw Error('Access denied');return {mobile,admin:isAdmin,assigned}}
function loginMobile(mobile){mobile=String(mobile).trim();if(!/^\d{10}$/.test(mobile))throw Error('Number not in contact master');let admin=ADMINS.includes(mobile),assigned=admin?[]:assigned_(mobile);if(!admin&&!assigned.length)throw Error('Number not in contact master');let token=newToken_(mobile);audit_(mobile,'login','');return {token,mobile,admin,assigned,workspace:workspace_(mobile)}}
function logoutMobile(token){}
function audit_(mobile,action,details){try{sheet_('Activity_Log').appendRow([new Date().toISOString(),mobile,action,details].map(clean_))}catch(e){}}
function feedback_(){return Object.fromEntries(read_('Farmer_Feedback',B).map(f=>[f.key,{...f,status:stat_(f.status)}]))}
// The full feedback sheet is read rarely; each save only adds to a small "recent changes" cache on top of it.
function feedbackCached_(){const k='fb:'+ver_();let v=cget_(k);if(!v){v=feedback_();try{cput_(k,v,1800)}catch(e){}}return Object.assign(v,cget_('fbd:'+ver_())||{})}
function noteFeedback_(item){try{const k='fbd:'+ver_(),d=cget_(k)||{};d[item.key]=item;cput_(k,d,21600)}catch(e){CacheService.getScriptCache().remove('fb:'+ver_()+':n')}}
function farmerBlock_(start,end){const k='fm:'+ver_()+':'+start+':'+end;let v=cget_(k);if(!v){v=sheet_('Farmer_Master').getRange(start,1,end-start+1,F.length).getDisplayValues();try{const z=zb64_(v);if(z.length<=450000)czPut_(k,z,21600)}catch(e){}}return v}
function replaceRows_(name,h,items){let s=sheet_(name);trimCols_(s,h.length);s.getRange(1,1,1,h.length).setValues([h]);let n=s.getLastRow()-1;if(n>0)s.getRange(2,1,n,h.length).clearContent();for(let i=0;i<items.length;i+=2000)write_(s,h,items.slice(i,i+2000),i+2)}
function dirty_(){setProp_('OVERVIEW_DIRTY','1');bump_()}
function fresh_(){return prop_('OVERVIEW_DIRTY')==='0'&&prop_('OVERVIEW_V')==='29'}
// Lock only when a rebuild is really needed. Never call ready_ while already holding the lock.
function ready_(){if(fresh_())return;lock_(()=>{PROPS_=null;if(!fresh_())rebuildOverview_()})}
function cat_(s){let n=norm_(s);if(['approved','autoapproved'].includes(n))return 'approved';if(!n||n==='missing'||/notregistered/.test(n))return 'notreg';if(/reject|den/.test(n))return 'rejected';if(/pend|process|under|wait|review|verif/.test(n))return 'pending';return 'other'}
function approved_(r){return ['approved','autoapproved'].includes(norm_(r.approval))}
const NONOWNER='Non-Landowner';
const INIT='Farmer ID Initiated';
function initDate_(f){if(!f)return '';let t=Date.parse(f.time);return Number.isFinite(t)?Utilities.formatDate(new Date(t),'Asia/Kolkata','yyyy-MM-dd'):''}
function hasId_(f){return /^\d{11}$/.test(String(f&&f.id||''))}
// Effective field status: INIT (Farmer ID Initiated) | NONOWNER | '' (not updated). Legacy statuses are mapped at read time.
function idRemark_(t){t=String(t||'');return /(created|completed|approved|registered|done)/i.test(t)&&!/\b(not|no|yet to|pending|without)\b.{0,20}(created|completed|approved|registered|done)/i.test(t)}
// Remarks that mean the record is NOT a real Farmer ID case (no land in farmer's name / training or mistake entries) -> always Non-Land Owner, whatever status or ID was saved.
function nonOwnerRemark_(t){t=String(t||'');return /\bno\s+land\b.{0,25}\bname\b/i.test(t)||/\bfor\s+training\b/i.test(t)||/\bcreated\s+by\s+\w+\s+by\s+mistake\b/i.test(t)}
const LEGACY_={'Completed':INIT,'Under Process':INIT,'Unable to Complete':NONOWNER,'Not Original':NONOWNER};
function stat_(s){s=String(s||'').trim();return LEGACY_[s]||s}
function eff_(f){if(!f)return '';let s=stat_(f.status);if(s===INIT)return INIT;if(s===NONOWNER)return NONOWNER;return ''}
function effLabel_(es){return es===INIT?'Farmer ID Initiated':es===NONOWNER?'Non-Land Owner Farmer':''}
function officialOriginal_(r){return !!r.id&&/original/i.test(r.remarks)&&!/\b(?:not|non)[ -]*original\b/i.test(r.remarks)}
function reportedPending_(r){return !(officialOriginal_(r)&&['approved','pending','rejected'].includes(cat_(r.approval)))}
function contrib_(r,f){let locked=approved_(r),ap=!locked&&cat_(r.approval)==='pending',es=locked||ap?'':eff_(f),ex=es===NONOWNER,init=es===INIT,dn=init&&hasId_(f),o=officialOriginal_(r)&&!ex,pending=!locked&&!ap&&!dn&&!ex,rp=reportedPending_(r),rj=cat_(r.approval)==='rejected'&&officialOriginal_(r),target=!locked&&!ap;return {original:+o,done:+dn,inprog:+ap,pending:+pending,process:+(pending&&init),unable:0,mistake:0,nonowner:+(ex||f?.status===NONOWNER),field_nonowner:+ex,nonowner_conflict:+(f?.status===NONOWNER&&(locked||ap)),reported_done:+(rp&&init),reported_excluded:+(rp&&ex),field_target:+target,field_updated:+(target&&!!es),rej_init:+(rj&&init),rej_nonowner:+(rj&&ex)}}
function rebuildOverview_(){let rows=read_('Farmer_Master',F),fb=feedback_(),cs=new Map(contacts_().map(c=>[loc_(c),c.v])),map=new Map(),blocks=[],prev='';for(let i=0;i<rows.length;i++){let r=rows[i],v=r.v,k=JSON.stringify([r.d,r.m,v]),raw=JSON.stringify([r.d,r.m,r.v]);if(raw!==prev){blocks.push({d:r.d,m:r.m,v:r.v,start:i+2,end:i+2});prev=raw}else blocks[blocks.length-1].end=i+2;if(!map.has(k))map.set(k,{d:r.d,m:r.m,v,total:0,original:0,system:0,invalid:0,done:0,pending:0,process:0,unable:0,mistake:0,inprog:0,approval:{},dates:{},pendApp:{},orig_approved:0,orig_rejected:0,orig_pending:0,orig_other:0,sys_generated:0,sys_notreg:0,no_id_other:0,nonowner:0,reported_done:0,reported_excluded:0,field_target:0,field_updated:0,field_nonowner:0,nonowner_conflict:0,rej_init:0,rej_nonowner:0});let a=map.get(k),o0=officialOriginal_(r),f=fb[r.key],sy=/system/i.test(r.remarks),c=contrib_(r,f),done=!!(c.done||c.process);a.total++;if(o0){let cc=cat_(r.approval);a['orig_'+(cc==='notreg'?'other':cc)]++}else if(sy){a.sys_generated++;a.sys_notreg+=cat_(r.approval)==='notreg'}else a.no_id_other++;a.system+=sy;a.invalid+=!r.id||(!o0&&!sy);for(let key of ['original','done','inprog','pending','process','unable','mistake','nonowner','reported_done','reported_excluded','field_target','field_updated','field_nonowner','nonowner_conflict','rej_init','rej_nonowner'])a[key]+=c[key];let st=r.approval||'Missing';a.approval[st]=(a.approval[st]||0)+1;if(c.pending)a.pendApp[st]=(a.pendApp[st]||0)+1;if(done&&initDate_(f))a.dates[initDate_(f)]=(a.dates[initDate_(f)]||0)+1;}replaceRows_('Overview_Areas',A,[...map.values()].map(a=>({...a,approval:JSON.stringify(a.approval),dates:JSON.stringify(a.dates),pendApp:JSON.stringify(a.pendApp)})));replaceRows_('Area_Index',I,blocks);SpreadsheetApp.flush();bump_();setProp_('OVERVIEW_V','29');setProp_('OVERVIEW_DIRTY','0')}
function decodeArea_(a){for(let k of ['total','original','system','invalid','done','pending','process','unable','mistake','inprog','orig_approved','orig_rejected','orig_pending','orig_other','sys_generated','sys_notreg','no_id_other','nonowner','reported_done','reported_excluded','field_target','field_updated','field_nonowner','nonowner_conflict','rej_init','rej_nonowner'])a[k]=Number(a[k]);a.approval=JSON.parse(a.approval||'{}');a.dates=JSON.parse(a.dates||'{}');a.pendApp=JSON.parse(a.pendApp||'{}');return a}
const VERSION='Farmer List v19 · reporting · build 31 (cached)';
function overview(token,plain,known){
 // While data is being rebuilt, answer from the last good copy instead of queueing every user behind the lock.
 let last=null,lastStamp='';if(!fresh_()){last=czGet_('ovlast');if(last)lastStamp=CacheService.getScriptCache().get('ovlast:stamp')||'';else ready_()}
 const a=token?auth_(token,false):null,allowed=a&&!a.admin?new Set(a.assigned.map(loc_)):null,meta={version:VERSION,assigned:a?.assigned||[],loadedAt:prop_('LAST_IMPORT')||''};
 meta.stamp=last?lastStamp:stamp_();if(last)meta.stale=true;
 if(known&&known===meta.stamp){meta.unchanged=true;return meta}
 if(!allowed&&plain!==true){meta.z=last||ovB64_();return meta}
 const pk=last?unz_(last):ovPack_();meta.keys=pk.keys;meta.rows=allowed?pk.rows.filter(r=>allowed.has(loc_({d:r[0],m:r[1],v:r[2]}))):pk.rows;return meta}
// ---- Public snapshot: village-level counts only (no farmer names or numbers), served by GitHub Pages instead of Apps Script ----
// Script properties needed: GH_REPO (owner/repo), GH_TOKEN (fine-grained token, Contents read+write on that repo only). Optional: GH_BRANCH.
function publishSnapshot(){
 const repo=prop_('GH_REPO'),token=prop_('GH_TOKEN');if(!repo||!token)throw Error('Set GH_REPO and GH_TOKEN in Script properties');
 ready_();PROPS_=null;const stamp=stamp_();if(prop_('SNAP_STAMP')===stamp){Logger.log('Snapshot already up to date');return}
 const body={version:VERSION,loadedAt:prop_('LAST_IMPORT')||'',stamp:stamp,z:ovB64_()};
 const url='https://api.github.com/repos/'+repo+'/contents/data/overview.json',branch=prop_('GH_BRANCH')||'main',headers={Authorization:'Bearer '+token,Accept:'application/vnd.github+json'};
 const cur=UrlFetchApp.fetch(url+'?ref='+encodeURIComponent(branch),{headers:headers,muteHttpExceptions:true}),code=cur.getResponseCode();
 if(code!==200&&code!==404)throw Error('GitHub read failed: '+code+' '+cur.getContentText().slice(0,200));
 const payload={message:'Update dashboard snapshot',branch:branch,content:Utilities.base64Encode(JSON.stringify(body),Utilities.Charset.UTF_8)};
 if(code===200)payload.sha=JSON.parse(cur.getContentText()).sha;
 const res=UrlFetchApp.fetch(url,{method:'put',headers:headers,contentType:'application/json',payload:JSON.stringify(payload),muteHttpExceptions:true});
 if(res.getResponseCode()>=300)throw Error('GitHub write failed: '+res.getResponseCode()+' '+res.getContentText().slice(0,200));
 setProp_('SNAP_STAMP',stamp);Logger.log('Snapshot published')}
function installSnapshotTrigger(){ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='publishSnapshot').forEach(t=>ScriptApp.deleteTrigger(t));ScriptApp.newTrigger('publishSnapshot').timeBased().everyMinutes(30).create()}
function findRow_(name,h,col,value){let s=sheet_(name),n=s.getLastRow()-1;if(n<1)return null;let hit=s.getRange(2,col,n,1).createTextFinder(value).matchEntireCell(true).matchCase(true).useRegularExpression(false).findNext();if(!hit)return null;let row=hit.getRow(),v=s.getRange(row,1,1,h.length).getDisplayValues()[0];return {row,item:Object.fromEntries(h.map((k,i)=>[k,v[i]]))}}
function updateOverviewFeedback_(r,old,item){let p=PropertiesService.getScriptProperties();if(p.getProperty('OVERVIEW_DIRTY')!=='0'||p.getProperty('OVERVIEW_V')!=='29')return;try{let v=r.v,s=sheet_('Overview_Areas'),n=s.getLastRow()-1;if(n<1){dirty_();return}let locations=s.getRange(2,1,n,3).getDisplayValues(),i=locations.findIndex(x=>x[0]===r.d&&x[1]===r.m&&x[2]===v);if(i<0){dirty_();return}let vals=s.getRange(i+2,1,1,A.length).getDisplayValues()[0],a=decodeArea_(Object.fromEntries(A.map((k,j)=>[k,vals[j]]))),c0=contrib_(r,old),c1=contrib_(r,item),before=!!(c0.done||c0.process),after=!!(c1.done||c1.process),od=initDate_(old),nd=initDate_(item);for(let k of ['original','done','pending','process','unable','mistake','nonowner','reported_done','reported_excluded','field_target','field_updated','field_nonowner','nonowner_conflict','rej_init','rej_nonowner'])a[k]+=c1[k]-c0[k];let pk=r.approval||'Missing';a.pendApp[pk]=(a.pendApp[pk]||0)+c1.pending-c0.pending;if(a.pendApp[pk]<=0)delete a.pendApp[pk];if(before&&od){a.dates[od]=(a.dates[od]||0)-1;if(a.dates[od]<=0)delete a.dates[od]}if(after&&nd)a.dates[nd]=(a.dates[nd]||0)+1;write_(s,A,[{...a,approval:JSON.stringify(a.approval),dates:JSON.stringify(a.dates),pendApp:JSON.stringify(a.pendApp)}],i+2);patchOv_(a)}catch(e){dirty_()}}
function officerData(token,d,m,v){const t0=Date.now();ready_();const pub=!token,a=pub?{admin:true,assigned:[]}:auth_(token,false);if(!d||!m)return {rows:[],feedback:{},note:'Select District and Mandal to view farmers; select Village to narrow the list.'};let allowed=new Set(a.assigned.map(loc_)),blocks=areaIndex_().filter(r=>(a.admin||allowed.has(loc_(r)))&&sameDist_(r.d,d)&&norm_(r.m)===norm_(m)&&(!v||norm_(r.v)===norm_(v))).map(r=>[Number(r.start),Number(r.end)]),count=blocks.reduce((n,b)=>n+b[1]-b[0]+1,0);if(count>15000)return {rows:[],feedback:{},note:'Select a village to view this large mandal.'};let merged=[];for(let b of blocks){let last=merged[merged.length-1];if(last&&last[1]+1===b[0])last[1]=b[1];else merged.push(b)}let rows=[],all=feedbackCached_(),fb={};for(let b of merged){for(let x of farmerBlock_(b[0],b[1])){let r=Object.fromEntries(F.map((k,i)=>[k,x[i]])),f=all[r.key];if(!sameDist_(r.d,d)||norm_(r.m)!==norm_(m)||(v&&norm_(r.v)!==norm_(v))||(!a.admin&&!allowed.has(loc_(r))))continue;if(pub){let key='public:'+rows.length;rows.push({d:r.d,m:r.m,v:r.v,name:r.name,id:r.id,approval:r.approval,orig:officialOriginal_(r),key});if(f)fb[key]={status:f.status,remarks:maskText_(f.remarks)};}else{rows.push(r);if(f)fb[r.key]=f;}}}console.log('officerData '+rows.length+' rows in '+(Date.now()-t0)+' ms');return {rows,feedback:fb}}
function saveOfficerFeedback(token,key,f){ready_();let a=auth_(token,false),r=findRow_('Farmer_Master',F,F.indexOf('key')+1,key)?.item;if(!r||!a.admin&&!a.assigned.some(c=>loc_(c)===loc_(r)))throw Error('Record not in assigned area');return lock_(()=>{PROPS_=null;r=findRow_('Farmer_Master',F,F.indexOf('key')+1,key)?.item;if(!r)throw Error('Record changed; reload the list');if(approved_(r))throw Error('Already approved in source data; no field update required.');if(cat_(r.approval)==='pending')throw Error('Approval already in process; no field update required.');if(![INIT,NONOWNER].includes(f.status))throw Error('Select a feedback status');if(f.status===NONOWNER&&!String(f.remarks||'').trim())throw Error('Please add a remark for Non-Land Owner Farmer');let eid=f.status===INIT?String(f.enrollment||'').trim():'';if(f.status===INIT&&!/^(?=.*\d)[A-Za-z0-9_\-\/ ]{6,60}$/.test(eid))throw Error('Enter the Enrollment ID or 11 digit APFR ID (letters, numbers, _ - / only)');let s=sheet_('Farmer_Feedback'),found=findRow_('Farmer_Feedback',B,1,key);let item={key,status:f.status,id:f.status===INIT?(/^\d{11}$/.test(eid)?eid:(found?.item.id||'')):'',enrollment:eid,date:eid&&/^\d{4}-\d{2}-\d{2}$/.test(f.date||'')?f.date:'',remarks:String(f.remarks||'').slice(0,2000),mobile:a.mobile,time:new Date().toISOString()};write_(s,B,[item],found?found.row:s.getLastRow()+1);append_('Feedback_History',B,[item]);updateOverviewFeedback_(r,found?.item,item);SpreadsheetApp.flush();noteFeedback_(item);setProp_('FBVER',String(Date.now()));audit_(a.mobile,'feedback',key);return item})}
// Abandoned previews leave Stage_* sheets and every import leaves a Backup_* sheet; Google Sheets stops at 10 million cells, which would break a later 15-day upload.
function dropStages_(){const ss=ss_(),p=PropertiesService.getScriptProperties();ss.getSheets().forEach(s=>{const n=s.getName();if(!/^Stage_/.test(n))return;let v=p.getProperty('stage:'+n.slice(6)),t=0;try{t=JSON.parse(v||'{}').t||0}catch(e){}if(!v||Date.now()-t>72e5){try{ss.deleteSheet(s)}catch(e){}p.deleteProperty('stage:'+n.slice(6))}})}
function pruneBackups_(keep){const ss=ss_(),g={};ss.getSheets().forEach(s=>{const m=/^(Backup_.+)_(\d+)$/.exec(s.getName());if(m)(g[m[1]]=g[m[1]]||[]).push({s,t:Number(m[2])})});for(const k in g){g[k].sort((a,b)=>b.t-a.t);g[k].slice(keep).forEach(x=>{try{ss.deleteSheet(x.s)}catch(e){}})}const cells=()=>ss.getSheets().reduce((n,s)=>n+s.getMaxRows()*s.getMaxColumns(),0);if(cells()>8e6)for(const k in g)g[k].slice(1,keep).forEach(x=>{try{ss.deleteSheet(x.s)}catch(e){}})}
function beginImport(token,type,category){let a=auth_(token,true);try{dropStages_();pruneBackups_(1)}catch(e){}if(!['farmers','contacts'].includes(type))throw Error('Invalid type');let id=Utilities.getUuid().replace(/-/g,''),s=ss_().insertSheet('Stage_'+id),h=type==='farmers'?F:C;trimCols_(s,h.length);s.getRange(1,1,1,h.length).setValues([h]);PropertiesService.getScriptProperties().setProperty('stage:'+id,JSON.stringify({type,category,mobile:a.mobile,t:Date.now()}));return id}
function stage_(token,id){let a=auth_(token,true),p=PropertiesService.getScriptProperties().getProperty('stage:'+id);if(!p||JSON.parse(p).mobile!==a.mobile)throw Error('Invalid import session');return {a,type:JSON.parse(p).type,category:JSON.parse(p).category,s:sheet_('Stage_'+id)}}
function uploadChunk(token,id,offset,items){let t=stage_(token,id),h=t.type==='farmers'?F:C;if(!Array.isArray(items)||items.length>2000||offset<0||offset%1)throw Error('Invalid batch');write_(t.s,h,items,offset+2);return offset+items.length}
function identity_(r){let id=String(r.id||'').trim();return id?'id:'+id:'missing:'+JSON.stringify([r.d,r.m,r.v,r.name,r.phone].map(norm_))}
function validFarmer_(r){return !!(r.d&&r.m&&r.v&&r.name)}
// Fresh Tier-2 load. Rules: (1) existing farmers are never deleted, (2) officer feedback keeps its key, (3) Non-Landowner status is never changed or dropped,
// even when the farmer's ID changes or the farmer becomes Pending/Approved in the new file, (4) a few bad rows never block the whole file.
function mergeFarmers_(old,incomingAll){
 const incoming=incomingAll.filter(validFarmer_),skipped=incomingAll.length-incoming.length;
 if(!incoming.length)throw Error('No valid farmer rows found (District, Mandal, Village and Farmer name are required).');
 const map=new Map(),seen=new Set(),fb=feedback_(),aliases=new Map(),newCount=new Map(),oldSig=new Map(),noSig=new Map(),noLoose=new Map(),incSig=new Map(),incLoose=new Map();let added=0,changed=0,dupes=0,oldDupes=0,linked=0,possible=0,nonOwnerTotal=0,nonOwnerLinked=0,approvedNow=0,pendingNow=0;
 const signature=r=>loc_(r)+'|'+norm_(r.name)+'|'+norm_(r.phone),loose=r=>loc_(r)+'|'+norm_(r.name),isNo=f=>!!f&&(f.status===NONOWNER||eff_(f)===NONOWNER);
 const add=(m,k,v)=>{if(!m.has(k))m.set(k,[]);m.get(k).push(v)},inc=(m,k)=>m.set(k,(m.get(k)||0)+1);
 for(const r of old){let k=identity_(r),prev=map.get(k);if(prev){oldDupes++;if(fb[r.key]&&(!fb[prev.key]||isNo(fb[r.key])&&!isNo(fb[prev.key])||fb[r.key].time>fb[prev.key].time&&isNo(fb[r.key])===isNo(fb[prev.key])))map.set(k,r)}else map.set(k,r)}
 for(const [k,r] of map){let f=fb[r.key];if(eff_(f)===INIT&&hasId_(f)&&!officialOriginal_(r))add(aliases,'id:'+f.id,k);if(norm_(r.phone)&&!officialOriginal_(r))add(oldSig,signature(r),k);if(isNo(f)){nonOwnerTotal++;add(noSig,signature(r),k);add(noLoose,loose(r),k)}}
 const idSeen=new Set();for(const r of incoming){let k=identity_(r);newCount.set(k,(newCount.get(k)||0)+1);if(!idSeen.has(k)){idSeen.add(k);inc(incSig,signature(r));inc(incLoose,loose(r))}}
 const original=new Set(map.keys()),matched=new Set();const transitions=[],free=x=>map.has(x)&&!newCount.has(x)&&!matched.has(x);
 for(const r of incoming){let k=identity_(r);if(seen.has(k)){dupes++;continue}seen.add(k);let prev=map.get(k),oldKey=k;
  if(!prev&&officialOriginal_(r)){const aa=(aliases.get(k)||[]).filter(x=>map.has(x)&&!newCount.has(x)&&!matched.has(x));if(aa.length===1&&newCount.get(k)===1){let candidate=map.get(aa[0]);if(loc_(candidate)===loc_(r)&&norm_(candidate.name)===norm_(r.name)){oldKey=aa[0];prev=candidate;map.delete(oldKey);linked++;}}if(!prev&&(aa.length||oldSig.has(signature(r))))possible++;}
  // Non-Landowner protection: ID changed (no-ID -> ID, system ID -> new ID) or row re-keyed. Link only when the match is unique on both sides.
  if(!prev){let c=(noSig.get(signature(r))||[]).filter(free);if(c.length===1&&incSig.get(signature(r))===1){oldKey=c[0];prev=map.get(oldKey)}else if(!c.length){let c2=(noLoose.get(loose(r))||[]).filter(free);if(c2.length===1&&incLoose.get(loose(r))===1&&(!norm_(r.phone)||!norm_(map.get(c2[0]).phone))){oldKey=c2[0];prev=map.get(oldKey)}}if(prev){map.delete(oldKey);linked++;nonOwnerLinked++}}
  let next={...r,key:prev?prev.key:k};if(!prev)added++;else{matched.add(oldKey);if(F.some(x=>String(prev[x]||'')!==String(next[x]||'')))changed++;if(!approved_(prev)&&approved_(next))approvedNow++;if(cat_(prev.approval)!=='pending'&&cat_(next.approval)==='pending')pendingNow++;}map.set(k,next);
  transitions.push({prev,next});
 }
 const rows=[...map.values()].sort((a,b)=>a.d.localeCompare(b.d)||a.m.localeCompare(b.m)||a.v.localeCompare(b.v)),keys=new Set(rows.map(r=>r.key)),orphanNonOwner=Object.values(fb).filter(f=>isNo(f)&&!keys.has(f.key)).length;
 const warning=old.length>=100&&incoming.length<old.length*0.5?'The new file has '+incoming.length+' farmers but the current master has '+old.length+'. Check that this is the full Tier-2 file.':'';
 return {rows,transitions,incoming,preview:{incoming:incoming.length,added,changed,duplicates:dupes,existingDuplicates:oldDupes,missing:[...original].filter(k=>!matched.has(k)).length,linked,possible,skipped,nonOwnerTotal,nonOwnerLinked,orphanNonOwner,approvedNow,pendingNow,warning}};
}
function previewImportServer(token,id){let t=stage_(token,id),items=read_('Stage_'+id,t.type==='farmers'?F:C);if(!items.length)throw Error('Empty import');return t.type==='farmers'?mergeFarmers_(read_('Farmer_Master',F),items).preview:{incoming:items.length}}
function commitImportServer(token,id){return lock_(()=>{let t=stage_(token,id),name=t.type==='farmers'?'Farmer_Master':'RSK_Contacts',h=t.type==='farmers'?F:C,old=sheet_(name),incoming=read_('Stage_'+id,h),items;if(!incoming.length)throw Error('Empty import');
if(t.type==='farmers'){items=null}else{let category=t.category;if(!['MAO','RSK'].includes(category))throw Error('Select contact category');if(incoming.some(x=>!x.d||!x.m||!/^\d{10}$/.test(x.mobile)||(category==='RSK'&&!x.v)||(category==='MAO'&&(x.v||x.role!=='MAO'))||(category==='RSK'&&x.role!=='VAA')))throw Error('Invalid contact rows');let keep=read_(name,C).filter(x=>category==='MAO'? !/^mao$/i.test(x.role): /^mao$|^dao$|^ada$/i.test(x.role));items=[...keep,...incoming]}
let snap=null;if(t.type==='farmers'){const before=read_(name,F),merge=mergeFarmers_(before,incoming);items=merge.rows;snap=prepareReport_(before,merge.incoming,merge);}
let n=t.s.getLastRow()-1;if(n)t.s.getRange(2,1,n,h.length).clearContent();for(let i=0;i<items.length;i+=10000)write_(t.s,h,items.slice(i,i+10000),i+2);SpreadsheetApp.flush();if(t.s.getLastRow()!==items.length+1)throw Error('Merged row count mismatch');dirty_();let backup='Backup_'+name+'_'+Date.now();old.setName(backup);try{t.s.setName(name)}catch(e){old.setName(name);throw e}let count=items.length;let reportWarning='';if(snap){try{activateReport_(snap)}catch(e){reportWarning='Import saved, report snapshot not activated: '+e.message;}}PropertiesService.getScriptProperties().deleteProperty('stage:'+id);try{pruneBackups_(2)}catch(e){}if(t.type==='farmers')PropertiesService.getScriptProperties().setProperty('LAST_IMPORT',new Date().toISOString());append_('Upload_History',HEAD.Upload_History,[{time:new Date().toISOString(),mobile:t.a.mobile,type:t.type,count}]);audit_(t.a.mobile,'import',t.type+': '+count);return {count,backup,reportWarning}})}
function cancelImport(token,id){let t=stage_(token,id);ss_().deleteSheet(t.s);PropertiesService.getScriptProperties().deleteProperty('stage:'+id)}
function getActivity(token){auth_(token,true);return read_('Activity_Log',HEAD.Activity_Log)}
function recordVisit(){}
function initializeDatabase() {
  setup_();
}
function initializeDatabaseV2() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  PropertiesService.getScriptProperties()
    .setProperty('DB_ID', ss.getId());

  for (const name of Object.keys(HEAD)) {
    console.log("Creating: " + name);

    const sheet = ss.getSheetByName(name)
      || ss.insertSheet(name);

    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, HEAD[name].length)
        .setValues([HEAD[name]]);

      sheet.setFrozenRows(1);
    }

    console.log("Ready: " + name);
  }

  PropertiesService.getScriptProperties()
    .setProperty('OVERVIEW_DIRTY', '1');

  SpreadsheetApp.flush();
  console.log("Database setup successful");
}

// V4: one compressed full-file request. Existing master remains untouched until confirm.
function stageFullImport(token,type,payload,expected,category){
  auth_(token,true);
  if(!['farmers','contacts'].includes(type)||!Number.isInteger(expected)||expected<1||expected>300000)throw Error('Invalid import size or type');
  const h=type==='farmers'?F:C;
  const rows=JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(payload),'application/gzip')).getDataAsString('UTF-8'));
  if(!Array.isArray(rows)||rows.length!==expected||rows.some(r=>!Array.isArray(r)||r.length!==h.length||r.some(v=>typeof v!=='string')))throw Error('Invalid file payload');
  let preview={incoming:rows.length};
  if(type==='farmers'){
    preview=lock_(()=>mergeFarmers_(read_('Farmer_Master',F),rows.map(r=>Object.fromEntries(F.map((k,i)=>[k,r[i]])))).preview);
  }else{
    if(!['MAO','RSK'].includes(category))throw Error('Select contact category');
    if(rows.some(r=>!r[0]||!r[1]||!/^\d{10}$/.test(r[3])||(category==='MAO'&&(r[2]||r[4]!=='MAO'))||(category==='RSK'&&(!r[2]||r[4]!=='VAA'))))throw Error('Invalid contact rows for selected category');
  }
  const id=beginImport(token,type,category);
  try{
    const t=stage_(token,id), sh=t.s, need=rows.length+1;
    if(sh.getMaxRows()<need)sh.insertRowsAfter(sh.getMaxRows(),need-sh.getMaxRows());
    sh.getRange(2,1,rows.length,h.length).setNumberFormat('@');
    const batch=10000;
    for(let i=0;i<rows.length;i+=batch){const part=rows.slice(i,i+batch).map(r=>r.map(clean_));sh.getRange(i+2,1,part.length,h.length).setValues(part);}
    SpreadsheetApp.flush();
    if(sh.getLastRow()!==need)throw Error('Staging row count mismatch');
    return {id,preview};
  }catch(e){try{cancelImport(token,id)}catch(_){}throw e;}
}
// Farmer list for a field follow-up status. Without a token (public view) mobile numbers are masked (last 4 digits shown) server-side. status: 'none' (not yet updated) | 'Farmer ID Initiated' | 'Non-Landowner' | 'updated' | 'netpending' | 'nonownerall'
// size=0 returns all matches (for CSV, max 60000). Login required; officers see only their assigned areas.
function maskKeep_(v,keep){v=String(v||'');return v.length<=keep?'*'.repeat(v.length):'*'.repeat(v.length-keep)+v.slice(-keep)}
function maskName_(v){return String(v||'').split(/\s+/).filter(Boolean).map(w=>w[0]+'*'.repeat(Math.min(w.length-1,5))).join(' ')}
function maskText_(v){return String(v||'').replace(/\d{6,}/g,x=>maskKeep_(x,3))}
function followFarmers(token,status,d,m,v,q,page,size,sel,sk,sd){
  ready_();
  let ck='';if(!token&&Number(size)){ck='ff:'+Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify([stamp_(),status,d,m,v,q,page,size,sel,sk,sd]),Utilities.Charset.UTF_8));const hit=cget_(ck);if(hit)return hit}
  const pub=!token,a=pub?{admin:true,assigned:[]}:auth_(token,false);
  if(!['none',INIT,NONOWNER,'updated','netpending','nonownerall','rejected'].includes(status))throw Error('Invalid status');
  const SEL=Array.isArray(sel)?sel.slice(0,500).filter(s=>Array.isArray(s)&&s.length>=2).map(s=>[String(s[0]),String(s[1]),String(s[2]||'')]):[],selOk=(dd,mm,vv)=>!SEL.length||SEL.some(s=>dd===s[0]&&mm===s[1]&&(!s[2]||norm_(vv)===norm_(s[2])));
  const allowed=new Set(a.assigned.map(loc_));
  const blocks=areaIndex_().filter(r=>(a.admin||allowed.has(loc_(r)))&&(!d||r.d===d)&&(!m||r.m===m)&&selOk(r.d,r.m,r.v)).map(r=>[Number(r.start),Number(r.end)]);
  const merged=[];for(const b of blocks){const last=merged[merged.length-1];if(last&&last[1]+1===b[0])last[1]=b[1];else merged.push(b)}
  const sh=sheet_('Farmer_Master'),fb=feedbackCached_(),nq=norm_(q),nv=norm_(v),out=[],cache=new Map();
  for(const b of merged){
    const arr=sh.getRange(b[0],1,b[1]-b[0]+1,F.length).getDisplayValues();
    for(const x of arr){
      if(!['netpending','nonownerall'].includes(status)&&(['approved','autoapproved'].includes(norm_(x[7]))||cat_(x[7])==='pending'))continue;
      const f=fb[x[14]],es=eff_(f),st=effLabel_(es);
      if(status==='rejected'){if(cat_(x[7])!=='rejected'||!officialOriginal_({id:x[3],remarks:x[6],approval:x[7]}))continue}else if(status==='nonownerall'){if(es!==NONOWNER&&f?.status!==NONOWNER)continue;}else if(status==='netpending'){if(!reportedPending_({id:x[3],remarks:x[6],approval:x[7]})||(es===NONOWNER||es===INIT))continue;}else if(status==='updated'){if(!es)continue}else if(status==='none'){if(es)continue}else if(es!==status)continue;
      const lk=x[0]+'|'+x[1]+'|'+x[2];let vv=cache.get(lk);
      if(vv===undefined){vv=x[2];cache.set(lk,vv)}
      if(nv&&norm_(vv)!==nv)continue;
      if(!selOk(x[0],x[1],vv))continue;
      if(nq&&!norm_(pub?x[4]+x[3]+maskKeep_(x[5],4)+vv:x[4]+x[3]+x[5]+vv).includes(nq))continue;
      const orig=officialOriginal_({id:x[3],remarks:x[6]});
      out.push(pub?{orig,d:x[0],m:x[1],v:vv,name:x[4],id:x[3],phone:maskKeep_(x[5],4),approval:x[7],status:st||'Not updated',fid:'',remarks:f?maskText_(f.remarks):'',time:f?f.time:'',by:maskKeep_(f?f.mobile:'',4)}
        :{orig,d:x[0],m:x[1],v:vv,name:x[4],id:x[3],phone:x[5],approval:x[7],status:st||'Not updated',fid:f?(f.enrollment||f.id):'',remarks:f?f.remarks:'',time:f?f.time:'',by:f?f.mobile:''});
    }
  }
  const SK=['d','m','v','name','id','phone','approval','status','fid','remarks','time'];
  if(SK.includes(sk)){const dir=Number(sd)<0?-1:1;out.sort((p,r2)=>String(p[sk]??'').localeCompare(String(r2[sk]??''),undefined,{numeric:true,sensitivity:'base'})*dir)}
  const total=out.length,n=Number(size)||0,p=Math.max(0,Number(page)||0);
  if(!n&&total>60000)throw Error('Select a smaller area (maximum 60,000 records per download).');const res={total,rows:n?out.slice(p*n,p*n+n):out};if(ck)try{cput_(ck,res,300)}catch(e){}return res;
}

function exportFarmers(token,d,m,v,sel){
  const pub=!token,a=pub?{admin:true,assigned:[]}:auth_(token,false);
  const SEL=Array.isArray(sel)?sel.slice(0,500).filter(s=>Array.isArray(s)&&s.length>=2).map(s=>[String(s[0]),String(s[1]),String(s[2]||'')]):[],selOk=(dd,mm,vv)=>!SEL.length||SEL.some(s=>dd===s[0]&&mm===s[1]&&(!s[2]||norm_(vv)===norm_(s[2])));
  ready_();
  const allowed=new Set(a.assigned.map(loc_)),nv=norm_(v);
  const blocks=areaIndex_().filter(r=>(a.admin||allowed.has(loc_(r)))&&(!d||r.d===d)&&(!m||r.m===m)&&selOk(r.d,r.m,r.v)&&(!nv||norm_(r.v)===nv)).map(r=>[Number(r.start),Number(r.end)]);
  if(blocks.reduce((n,x)=>n+x[1]-x[0]+1,0)>60000)throw Error('Too many records; select a district, mandal or village (max 60,000 farmers per download).');
  const merged=[];for(const b of blocks){const last=merged[merged.length-1];if(last&&last[1]+1===b[0])last[1]=b[1];else merged.push(b)}
  const sh=sheet_('Farmer_Master'),fb=feedbackCached_(),rows=[];
  for(const b of merged)for(const x of sh.getRange(b[0],1,b[1]-b[0]+1,F.length).getDisplayValues()){
    const r=Object.fromEntries(F.map((k,i)=>[k,x[i]])),f=fb[r.key],label=effLabel_(eff_(f))||(approved_(r)?'Already Approved':cat_(r.approval)==='pending'?'Approval in process':'Not Updated');
    rows.push({District:r.d,Mandal:r.m,Village_RSK:r.v,Farmer:r.name,Farmer_ID:r.id,Mobile:pub?maskKeep_(r.phone,4):r.phone,Approval_Status:r.approval,Feedback:label,Updated_ID:pub?'':(f?f.id:''),Enrollment_ID:pub?'':(f?f.enrollment:''),Completion_Date:f?f.date:'',Remarks:f?(pub?maskText_(f.remarks):f.remarks):'',Updated_on:f?f.time:''});
  }
  return {rows};
}
// JSON API so Index.html can be hosted outside Apps Script (GitHub Pages etc.). Deploy as Web app: Execute as Me, Access: Anyone.
function doPost(e){
  const API={overview,loginMobile,logoutMobile,resumeSession,reportCatalog,reportCompare,reportDaily,officerData,saveOfficerFeedback,followFarmers,exportFarmers,getActivity,recordVisit,stageFullImport,commitImportServer,cancelImport,getInitiated,importInitiated};
  let out;
  try{
    const req=JSON.parse(e.postData.contents);
    if(!Object.prototype.hasOwnProperty.call(API,req.fn))throw Error('Unknown function');
    const data=API[req.fn].apply(null,Array.isArray(req.args)?req.args:[]);
    out={ok:true,data:data===undefined?null:data};
  }catch(err){out={ok:false,error:String(err&&err.message||err)}}
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// V19 additive reporting. No changes to existing master or feedback sheet schemas.
const RH=['report','time','kind','state','count','incoming','possible','linked'];
const RA=['report','d','m','v','total','original','registered','approvalPending','rejected','pending','nonowner','fieldDone','netPending','rawTotal','rawOriginal','rawRegistered','newFR','newNonFR','converted','approvedConverted'];
function ensureReportSheets_(){let ss=ss_();for(const [name,head] of [['Report_History',RH],['Report_Abstract_History',RA]]){let s=ss.getSheetByName(name);if(!s){s=ss.insertSheet(name);trimCols_(s,head.length);write_(s,head,[Object.fromEntries(head.map(k=>[k,k]))],1);s.setFrozenRows(1)}else if(s.getRange(1,1,1,head.length).getDisplayValues()[0].join('|')!==head.join('|'))throw Error('Unexpected '+name+' schema; existing data left unchanged');}}
function workspace_(mobile){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,'tier2-workspace:'+mobile)).replace(/=+$/,'')}
function resumeSession(token){let a=auth_(token,false);return {...a,token,workspace:workspace_(a.mobile)}}
function reportAgg_(id,master,raw,transitions,fb){const m=new Map(),get=r=>{let k=JSON.stringify([r.d,r.m,r.v]);if(!m.has(k)){let a={report:id,d:r.d,m:r.m,v:r.v};for(const c of RA.slice(4))a[c]=0;m.set(k,a)}return m.get(k)};
 for(const r of master){let a=get(r),o=officialOriginal_(r),c=cat_(r.approval),f=contrib_(r,fb[r.key]);a.total++;a.original+=+o;a.registered+=+(o&&c==='approved');a.approvalPending+=+(o&&c==='pending');a.rejected+=+(o&&c==='rejected');a.pending+=+reportedPending_(r);a.nonowner+=f.nonowner;a.fieldDone+=f.reported_done;a.netPending+=+reportedPending_(r)-f.reported_done-f.reported_excluded;}
 const seen=new Set();for(const r of raw){let k=identity_(r);if(seen.has(k))continue;seen.add(k);let a=get(r),o=officialOriginal_(r);a.rawTotal++;a.rawOriginal+=+o;a.rawRegistered+=+(o&&approved_(r));}
 for(const {prev,next} of transitions){let a=get(next),o=officialOriginal_(next);if(!prev){a[o?'newFR':'newNonFR']++}else{a.converted+=+(!officialOriginal_(prev)&&o);a.approvedConverted+=+(!(officialOriginal_(prev)&&approved_(prev))&&o&&approved_(next));}}
 return [...m.values()];}
function saveReport_(master,raw,transitions,kind,meta,fb,state){const id=Utilities.getUuid(),time=new Date().toISOString(),rows=reportAgg_(id,master,raw,transitions,fb);for(let i=0;i<rows.length;i+=2000)append_('Report_Abstract_History',RA,rows.slice(i,i+2000));append_('Report_History',RH,[{report:id,time,kind,state,count:master.length,incoming:raw.length,possible:meta.possible||0,linked:meta.linked||0}]);return id;}
function prepareReport_(before,incoming,merge){ensureReportSheets_();let fb=feedback_();if(before.length&&!read_('Report_History',RH).some(r=>r.state==='Committed'))saveReport_(before,[],[],'Existing master baseline (captured now)',{},fb,'Committed');return saveReport_(merge.rows,incoming,merge.transitions,'Report upload',merge.preview,fb,'Prepared');}
function activateReport_(id){let r=findRow_('Report_History',RH,1,id);if(!r)throw Error('Snapshot not found');write_(sheet_('Report_History'),RH,[{...r.item,state:'Committed'}],r.row)}
function reportCatalog(token){auth_(token,true);return lock_(()=>{ensureReportSheets_();let a=read_('Report_History',RH).filter(r=>r.state==='Committed');if(!a.length){const master=read_('Farmer_Master',F);if(master.length){saveReport_(master,[],[],'Existing master baseline (captured now)',{},feedback_(),'Committed');a=read_('Report_History',RH).filter(r=>r.state==='Committed')}}return a})}
function reportCompare(token,from,to){auth_(token,true);return lock_(()=>{ensureReportSheets_();const history=read_('Report_History',RH).filter(r=>r.state==='Committed'),i=history.findIndex(r=>r.report===from),j=history.findIndex(r=>r.report===to);if(i<0||j<0||i>j)throw Error('Choose available reports in chronological order');let a=[],b=[];const sh=sheet_('Report_Abstract_History'),last=sh.getLastRow();if(last>1){const ids=sh.getRange(2,1,last-1,1).getDisplayValues();for(let x=0;x<ids.length;){let id=ids[x][0],y=x+1;while(y<ids.length&&ids[y][0]===id)y++;if(id===from||id===to){let list=sh.getRange(x+2,1,y-x,RA.length).getDisplayValues().map(v=>Object.fromEntries(RA.map((k,z)=>[k,z<4?v[z]:Number(v[z])])));if(id===from)a.push(...list);if(id===to)b.push(...list);}x=y;}}
 const areas=new Map(),start=Date.parse(history[i].time),end=Date.parse(history[j].time),unique=new Set();let unmatched=0;
 if(i!==j){const master=new Map(read_('Farmer_Master',F).map(r=>[r.key,r]));for(const f of read_('Feedback_History',B)){let t=Date.parse(f.time);if(!(t>start&&t<=end)||!(f.status||f.remarks)||unique.has(f.key))continue;unique.add(f.key);const r=master.get(f.key);if(!r){unmatched++;continue}let k=JSON.stringify([r.d,r.m,r.v]);if(!areas.has(k))areas.set(k,{d:r.d,m:r.m,v:r.v,updated:0});areas.get(k).updated++;}}
 return {from:history[i],to:history[j],a,b,effort:[...areas.values()],unmatched,adjacent:j===i+1};})}

function reportDaily(token){auth_(token,true);return lock_(()=>{let days=new Map(),now=new Date(),cut=Utilities.formatDate(new Date(now.getTime()-29*864e5),'Asia/Kolkata','yyyy-MM-dd');for(const f of read_('Feedback_History',B)){let t=Date.parse(f.time);if(!Number.isFinite(t))continue;let day=Utilities.formatDate(new Date(t),'Asia/Kolkata','yyyy-MM-dd');if(day<cut||t>now.getTime())continue;if(!days.has(day))days.set(day,new Map());let m=days.get(day),prev=m.get(f.key);if(!prev||Date.parse(prev.time)<=t)m.set(f.key,f)}return [...days].sort((a,b)=>a[0].localeCompare(b[0])).map(([date,m])=>{let a=[...m.values()];return {date,updated:a.filter(f=>eff_(f)).length,completed:a.filter(f=>eff_(f)===INIT).length,excluded:a.filter(f=>eff_(f)===NONOWNER).length}})})}
// DIAGNOSTIC (run from the Apps Script editor, then open View > Logs / Execution log). Does not change any data.
function diagStatus(){const m={};for(const f of read_('Farmer_Feedback',B)){const k=JSON.stringify(f.status||'');m[k]=(m[k]||0)+1}Logger.log('Farmer_Feedback status values: '+JSON.stringify(m,null,1));const h={};for(const f of read_('Feedback_History',B)){const k=JSON.stringify(f.status||'');h[k]=(h[k]||0)+1}Logger.log('Feedback_History status values: '+JSON.stringify(h,null,1));const p=PropertiesService.getScriptProperties();Logger.log('OVERVIEW_V='+p.getProperty('OVERVIEW_V')+' OVERVIEW_DIRTY='+p.getProperty('OVERVIEW_DIRTY'))}
// Run once from the editor if the dashboard stays empty: shows the real error (e.g. timeout) instead of a blank page.
function diagRebuild(){const t=Date.now();rebuildOverview_();Logger.log('Overview rebuilt in '+(Date.now()-t)/1000+' s')}
// Run from the editor when the workbook hits the cell limit. Do not run while an upload is in progress.
// Deletes leftover Stage_ sheets and all but the newest backup of each master, and trims blank rows. Also trims blank columns. Data is not touched.
function freeSpace(){lock_(()=>{const ss=ss_(),size=()=>ss.getSheets().reduce((n,s)=>n+s.getMaxRows()*s.getMaxColumns(),0),report=t=>{Logger.log(t+': '+size()+' cells');ss.getSheets().forEach(s=>Logger.log('  '+s.getName()+' = '+s.getMaxRows()*s.getMaxColumns()+' cells ('+s.getMaxRows()+' rows x '+s.getMaxColumns()+' cols, data rows '+s.getLastRow()+')'))};
Logger.log(ss.getUrl());report('Before');ss.getSheets().filter(s=>/^Stage_/.test(s.getName())).forEach(s=>{PropertiesService.getScriptProperties().deleteProperty('stage:'+s.getName().slice(6));ss.deleteSheet(s)});pruneBackups_(1);
ss.getSheets().forEach(s=>{const keep=Math.max(s.getLastRow(),s.getFrozenRows()+1)+100,max=s.getMaxRows();if(max>keep)s.deleteRows(keep+1,max-keep);const used=Math.max(1,s.getLastColumn(),(HEAD[s.getName()]||[]).length),cols=s.getMaxColumns();if(cols>used)s.deleteColumns(used+1,cols-used)});SpreadsheetApp.flush();report('After')})}

// ---- ID Initiated tracking (additive). Stores village-level counts only; no farmer names, IDs or mobiles. ----
const IH=['d','m','v','approved','pending','rejected','notEnrolled'];
function getInitiated(){
  const s=ss_().getSheetByName('ID_Initiated'),meta=JSON.parse(PropertiesService.getScriptProperties().getProperty('INIT_META')||'null');
  if(!s||s.getLastRow()<2)return {rows:[],meta:null};
  return {rows:s.getRange(2,1,s.getLastRow()-1,IH.length).getDisplayValues().map(r=>r.map((x,i)=>i<3?x:Number(x))),meta};
}
// Each upload REPLACES the earlier tracking data. Farmer_Master and feedback sheets are not touched.
function importInitiated(token,rows,file,asOn){
  const a=auth_(token,true);
  if(!Array.isArray(rows)||!rows.length||rows.length>20000||rows.some(r=>!Array.isArray(r)||r.length!==IH.length||r.slice(3).some(n=>!Number.isInteger(n)||n<0)))throw Error('Invalid ID Initiated data');
  return lock_(()=>{
    const ss=ss_();let s=ss.getSheetByName('ID_Initiated');
    if(!s){s=ss.insertSheet('ID_Initiated');trimCols_(s,IH.length)}
    s.clearContents();
    write_(s,IH,[IH,...rows].map(r=>Object.fromEntries(IH.map((k,i)=>[k,r[i]]))),1);
    s.setFrozenRows(1);
    const total=rows.reduce((t,r)=>t+r[3]+r[4]+r[5]+r[6],0),meta={time:new Date().toISOString(),file:String(file||'').slice(0,150),total,asOn:Number.isFinite(Date.parse(asOn))?new Date(asOn).toISOString():''};
    PropertiesService.getScriptProperties().setProperty('INIT_META',JSON.stringify(meta));
    SpreadsheetApp.flush();audit_(a.mobile,'import','id-initiated: '+total);
    return meta;
  });
}
