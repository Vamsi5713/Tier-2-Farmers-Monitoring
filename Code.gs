const ADMIN='9515851214';
const F=['d','m','v','id','name','phone','remarks','approval','bags','enrollment','sourceDate','tier','type','subType','key'];
const C=['d','m','v','mobile','role'];
const B=['key','status','id','date','remarks','mobile','time'];
const A=['d','m','v','total','original','system','invalid','done','pending','approval','dates','process','unable','mistake','inprog','pendApp','orig_approved','orig_rejected','orig_pending','orig_other','sys_generated','sys_notreg','no_id_other'];
const I=['d','m','v','start','end'];
const HEAD={Overview_Areas:A,Area_Index:I,Farmer_Master:F,RSK_Contacts:C,Farmer_Feedback:B,Feedback_History:B,Activity_Log:['time','mobile','action','details'],Upload_History:['time','mobile','type','count']};
// Run once in a standalone Apps Script project, or a script bound to an empty sheet.
function setup_(){let p=PropertiesService.getScriptProperties(), id=p.getProperty('DB_ID');let ss=id?SpreadsheetApp.openById(id):SpreadsheetApp.getActiveSpreadsheet()||SpreadsheetApp.create('Tier-2 Farmer Monitoring Database');p.setProperty('DB_ID',ss.getId());Object.keys(HEAD).forEach(n=>{let s=ss.getSheetByName(n)||ss.insertSheet(n);trimCols_(s,HEAD[n].length);if(!s.getLastRow()){s.getRange(1,1,1,HEAD[n].length).setValues([HEAD[n]]);s.setFrozenRows(1);}});p.setProperty('OVERVIEW_DIRTY','1');Logger.log(ss.getUrl());return ss.getUrl()}
function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('Tier-2 Farmer Monitoring');}
function ss_(){let id=PropertiesService.getScriptProperties().getProperty('DB_ID');if(!id)throw Error('Run setup_ once in Apps Script');return SpreadsheetApp.openById(id)}
function sheet_(n){let s=ss_().getSheetByName(n);if(!s)throw Error('Missing sheet '+n);return s}
function read_(n,h){let s=sheet_(n),count=s.getLastRow()-1;if(count<1)return [];return s.getRange(2,1,count,h.length).getDisplayValues().map(a=>Object.fromEntries(h.map((k,i)=>[k,a[i]])))}
function clean_(v){let s=String(v??'');return /^[=+\-@]/.test(s)?"'"+s:s}
function trimCols_(s,n){let max=s.getMaxColumns();if(max>n)s.deleteColumns(n+1,max-n);else if(max<n)s.insertColumnsAfter(max,n-max)}
function write_(s,h,rows,start){if(!rows.length)return;let end=start+rows.length-1;if(s.getMaxRows()<end)s.insertRowsAfter(s.getMaxRows(),end-s.getMaxRows());let r=s.getRange(start,1,rows.length,h.length);r.setNumberFormat('@');r.setValues(rows.map(o=>h.map(k=>clean_(o[k]))))}
function append_(n,h,rows){let s=sheet_(n);write_(s,h,rows,s.getLastRow()+1)}
function lock_(fn){let l=LockService.getScriptLock();l.waitLock(30000);try{return fn()}finally{l.releaseLock()}}
function norm_(v){return String(v??'').trim().toLowerCase().replace(/[^\p{L}\p{N}]/gu,'')}
function loc_(r){return [r.d,r.m,r.v].map(norm_).join('|')}
function contacts_(){return read_('RSK_Contacts',C)}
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
function assigned_(mobile){
  const cs=contacts_().filter(c=>c.mobile===mobile&&!/^(dao|ada)$/i.test(c.role));
  if(!cs.length)return [];
  const areas=read_('Area_Index',I),out=new Map();
  for(const c of cs){
    const mao=/^mao$/i.test(c.role);
    const matches=mao?areas.filter(r=>sameDist_(c.d,r.d)&&norm_(c.m)===norm_(r.m)):rskAreas_(c,areas);
    for(const r of matches){const k=loc_(r);if(!out.has(k)||mao)out.set(k,{...c,d:r.d,m:r.m,v:r.v,rskName:mao?'':c.v});}
    // Preserve login for unmapped contacts, but their unmatched names grant no additional village access.
    if(!matches.length&&!mao&&!out.has(loc_(c)))out.set(loc_(c),{...c,rskName:c.v});
  }
  return [...out.values()];
}
function auth_(token,admin){let t=CacheService.getScriptCache().get('session:'+String(token||''));if(!t)throw Error('Login expired; login again');let mobile=t, isAdmin=mobile===ADMIN, assigned=isAdmin?[]:assigned_(mobile);if(admin&&!isAdmin||!isAdmin&&!assigned.length)throw Error('Access denied');return {mobile,admin:isAdmin,assigned}}
function loginMobile(mobile){mobile=String(mobile).trim();let admin=mobile===ADMIN,assigned=admin?[]:assigned_(mobile);if(!/^\d{10}$/.test(mobile)||!admin&&!assigned.length)throw Error('Number not in contact master');let token=Utilities.getUuid()+Utilities.getUuid();CacheService.getScriptCache().put('session:'+token,mobile,21600);lock_(()=>audit_(mobile,'login',''));return {token,mobile,admin,assigned}}
function logoutMobile(token){CacheService.getScriptCache().remove('session:'+token)}
function audit_(mobile,action,details){append_('Activity_Log',HEAD.Activity_Log,[{time:new Date().toISOString(),mobile,action,details}])}
function feedback_(){return Object.fromEntries(read_('Farmer_Feedback',B).map(f=>[f.key,f]))}
function replaceRows_(name,h,items){let s=sheet_(name);trimCols_(s,h.length);s.getRange(1,1,1,h.length).setValues([h]);let n=s.getLastRow()-1;if(n>0)s.getRange(2,1,n,h.length).clearContent();for(let i=0;i<items.length;i+=2000)write_(s,h,items.slice(i,i+2000),i+2)}
function dirty_(){PropertiesService.getScriptProperties().setProperty('OVERVIEW_DIRTY','1')}
function ready_(){let p=PropertiesService.getScriptProperties();if(p.getProperty('OVERVIEW_DIRTY')!=='0'||p.getProperty('OVERVIEW_V')!=='8')rebuildOverview_()}
function cat_(s){let n=norm_(s);if(['approved','autoapproved'].includes(n))return 'approved';if(!n||n==='missing'||/notregistered/.test(n))return 'notreg';if(/reject|den/.test(n))return 'rejected';if(/pend|process|under|wait|review|verif/.test(n))return 'pending';return 'other'}
function approved_(r){return ['approved','autoapproved'].includes(norm_(r.approval))}
function contrib_(r,f){let locked=approved_(r),ap=!locked&&cat_(r.approval)==='pending',st=locked||ap?'':f?.status,mi=st==='Not Original',o=/original/i.test(r.remarks)&&!!r.id&&!mi,dn=st==='Completed',pending=!locked&&!ap&&!dn;return {original:+o,done:+dn,inprog:+ap,pending:+pending,process:+(pending&&st==='Under Process'),unable:+(pending&&st==='Unable to Complete'),mistake:+(pending&&mi)}}
function rebuildOverview_(){let rows=read_('Farmer_Master',F),fb=feedback_(),cs=new Map(contacts_().map(c=>[loc_(c),c.v])),map=new Map(),blocks=[],prev='';for(let i=0;i<rows.length;i++){let r=rows[i],v=r.v,k=JSON.stringify([r.d,r.m,v]),raw=JSON.stringify([r.d,r.m,r.v]);if(raw!==prev){blocks.push({d:r.d,m:r.m,v:r.v,start:i+2,end:i+2});prev=raw}else blocks[blocks.length-1].end=i+2;if(!map.has(k))map.set(k,{d:r.d,m:r.m,v,total:0,original:0,system:0,invalid:0,done:0,pending:0,process:0,unable:0,mistake:0,inprog:0,approval:{},dates:{},pendApp:{},orig_approved:0,orig_rejected:0,orig_pending:0,orig_other:0,sys_generated:0,sys_notreg:0,no_id_other:0});let a=map.get(k),o0=/original/i.test(r.remarks)&&!!r.id,f=fb[r.key],sy=/system/i.test(r.remarks),c=contrib_(r,f),done=!!c.done;a.total++;if(o0){let cc=cat_(r.approval);a['orig_'+(cc==='notreg'?'other':cc)]++}else if(sy){a.sys_generated++;a.sys_notreg+=cat_(r.approval)==='notreg'}else a.no_id_other++;a.system+=sy;a.invalid+=!r.id||(!o0&&!sy);for(let key of ['original','done','inprog','pending','process','unable','mistake'])a[key]+=c[key];let st=r.approval||'Missing';a.approval[st]=(a.approval[st]||0)+1;if(c.pending)a.pendApp[st]=(a.pendApp[st]||0)+1;if(done&&f.date)a.dates[f.date]=(a.dates[f.date]||0)+1;}replaceRows_('Overview_Areas',A,[...map.values()].map(a=>({...a,approval:JSON.stringify(a.approval),dates:JSON.stringify(a.dates),pendApp:JSON.stringify(a.pendApp)})));replaceRows_('Area_Index',I,blocks);PropertiesService.getScriptProperties().setProperty('OVERVIEW_DIRTY','0');PropertiesService.getScriptProperties().setProperty('OVERVIEW_V','8')}
function decodeArea_(a){for(let k of ['total','original','system','invalid','done','pending','process','unable','mistake','inprog','orig_approved','orig_rejected','orig_pending','orig_other','sys_generated','sys_notreg','no_id_other'])a[k]=Number(a[k]);a.approval=JSON.parse(a.approval||'{}');a.dates=JSON.parse(a.dates||'{}');a.pendApp=JSON.parse(a.pendApp||'{}');return a}
function overview(token){return lock_(()=>{ready_();let a=token?auth_(token,false):null, allowed=a&&!a.admin?new Set(a.assigned.map(loc_)):null;return {areas:read_('Overview_Areas',A).filter(r=>!allowed||allowed.has(loc_(r))).map(decodeArea_),assigned:a?.assigned||[],loadedAt:PropertiesService.getScriptProperties().getProperty('LAST_IMPORT')||''}})}
function findRow_(name,h,col,value){let s=sheet_(name),n=s.getLastRow()-1;if(n<1)return null;let hit=s.getRange(2,col,n,1).createTextFinder(value).matchEntireCell(true).matchCase(true).useRegularExpression(false).findNext();if(!hit)return null;let row=hit.getRow(),v=s.getRange(row,1,1,h.length).getDisplayValues()[0];return {row,item:Object.fromEntries(h.map((k,i)=>[k,v[i]]))}}
function updateOverviewFeedback_(r,old,item){let p=PropertiesService.getScriptProperties();if(p.getProperty('OVERVIEW_DIRTY')!=='0'||p.getProperty('OVERVIEW_V')!=='8')return;try{let cs=contacts_(),v=r.v,s=sheet_('Overview_Areas'),n=s.getLastRow()-1;if(n<1){dirty_();return}let locations=s.getRange(2,1,n,3).getDisplayValues(),i=locations.findIndex(x=>x[0]===r.d&&x[1]===r.m&&x[2]===v);if(i<0){dirty_();return}let vals=s.getRange(i+2,1,1,A.length).getDisplayValues()[0],a=decodeArea_(Object.fromEntries(A.map((k,j)=>[k,vals[j]]))),c0=contrib_(r,old),c1=contrib_(r,item),before=!!c0.done,after=!!c1.done;for(let k of ['original','done','pending','process','unable','mistake'])a[k]+=c1[k]-c0[k];let pk=r.approval||'Missing';a.pendApp[pk]=(a.pendApp[pk]||0)+c1.pending-c0.pending;if(a.pendApp[pk]<=0)delete a.pendApp[pk];if(before&&old.date){a.dates[old.date]=(a.dates[old.date]||0)-1;if(a.dates[old.date]<=0)delete a.dates[old.date]}if(after&&item.date)a.dates[item.date]=(a.dates[item.date]||0)+1;write_(s,A,[{...a,approval:JSON.stringify(a.approval),dates:JSON.stringify(a.dates),pendApp:JSON.stringify(a.pendApp)}],i+2)}catch(e){dirty_()}}
function officerData(token,d,m,v){return lock_(()=>{ready_();const pub=!token,a=pub?{admin:true,assigned:[]}:auth_(token,false);if(!d||!m)return {rows:[],feedback:{},note:'Select District and Mandal to view farmers; select Village to narrow the list.'};let allowed=new Set(a.assigned.map(loc_)),cs=new Map(contacts_().filter(c=>c.v).map(c=>[loc_(c),c.v])),blocks=read_('Area_Index',I).filter(r=>(a.admin||allowed.has(loc_(r)))&&r.d===d&&r.m===m&&(!v||norm_(r.v)===norm_(v))).map(r=>[Number(r.start),Number(r.end)]),count=blocks.reduce((n,b)=>n+b[1]-b[0]+1,0);if(count>15000)return {rows:[],feedback:{},note:'Select a village to view this large mandal.'};let merged=[];for(let b of blocks){let last=merged[merged.length-1];if(last&&last[1]+1===b[0])last[1]=b[1];else merged.push(b)}let sh=sheet_('Farmer_Master'),rows=[],all=feedback_(),fb={};for(let b of merged){for(let x of sh.getRange(b[0],1,b[1]-b[0]+1,F.length).getDisplayValues()){let r=Object.fromEntries(F.map((k,i)=>[k,x[i]])),f=all[r.key];if(pub){let key='public:'+rows.length;rows.push({d:r.d,m:r.m,v:r.v,name:r.name,id:r.id,approval:r.approval,key});if(f)fb[key]={status:f.status,remarks:maskText_(f.remarks)};}else{rows.push(r);if(f)fb[r.key]=f;}}}return {rows,feedback:fb}})}
function saveOfficerFeedback(token,key,f){return lock_(()=>{let a=auth_(token,false),r=findRow_('Farmer_Master',F,F.indexOf('key')+1,key)?.item;if(!r||!a.admin&&!a.assigned.some(c=>loc_(c)===loc_(r)))throw Error('Record not in assigned area');if(approved_(r))throw Error('Already approved in source data; no field update required.');if(cat_(r.approval)==='pending')throw Error('Approval already in process; no field update required.');if(!['','Completed','Under Process','Unable to Complete','Not Original'].includes(f.status))throw Error('Invalid status');if(['Unable to Complete','Not Original'].includes(f.status)&&!String(f.remarks||'').trim())throw Error('Please add a remark for this status');if(f.status==='Completed'&&(!/^\d{11}$/.test(f.id)||!/^\d{4}-\d{2}-\d{2}$/.test(f.date)||f.date>Utilities.formatDate(new Date(),'Asia/Kolkata','yyyy-MM-dd')))throw Error('Enter valid 11 digit ID and completion date');let item={key,status:f.status,id:String(f.id||''),date:f.status==='Completed'?f.date:'',remarks:String(f.remarks||'').slice(0,2000),mobile:a.mobile,time:new Date().toISOString()};let s=sheet_('Farmer_Feedback'),found=findRow_('Farmer_Feedback',B,1,key);write_(s,B,[item],found?found.row:s.getLastRow()+1);append_('Feedback_History',B,[item]);updateOverviewFeedback_(r,found?.item,item);audit_(a.mobile,'feedback',key);return item})}
function beginImport(token,type,category){let a=auth_(token,true);if(!['farmers','contacts'].includes(type))throw Error('Invalid type');let id=Utilities.getUuid().replace(/-/g,''),s=ss_().insertSheet('Stage_'+id),h=type==='farmers'?F:C;trimCols_(s,h.length);s.getRange(1,1,1,h.length).setValues([h]);PropertiesService.getScriptProperties().setProperty('stage:'+id,JSON.stringify({type,category,mobile:a.mobile}));return id}
function stage_(token,id){let a=auth_(token,true),p=PropertiesService.getScriptProperties().getProperty('stage:'+id);if(!p||JSON.parse(p).mobile!==a.mobile)throw Error('Invalid import session');return {a,type:JSON.parse(p).type,category:JSON.parse(p).category,s:sheet_('Stage_'+id)}}
function uploadChunk(token,id,offset,items){let t=stage_(token,id),h=t.type==='farmers'?F:C;if(!Array.isArray(items)||items.length>2000||offset<0||offset%1)throw Error('Invalid batch');write_(t.s,h,items,offset+2);return offset+items.length}
function identity_(r){let id=String(r.id||'').trim();return id?'id:'+id:'missing:'+JSON.stringify([r.d,r.m,r.v,r.name,r.phone].map(norm_))}
function mergeFarmers_(old,incoming){
  const map=new Map(), seen=new Set(), fb=feedback_();let added=0,changed=0,dupes=0,oldDupes=0;
  for(const r of old){let k=identity_(r),prev=map.get(k);if(prev){oldDupes++;if(fb[r.key]&&(!fb[prev.key]||fb[r.key].time>fb[prev.key].time))map.set(k,r)}else map.set(k,r)}
  const original=new Set(map.keys());
  for(const r of incoming){if(!r.d||!r.m||!r.v||!r.name)throw Error('Missing required farmer fields');let k=identity_(r);if(seen.has(k)){dupes++;continue}seen.add(k);let prev=map.get(k);let next={...r,key:prev?prev.key:k};if(!prev)added++;else if(F.some(x=>String(prev[x]||'')!==String(next[x]||'')))changed++;map.set(k,next)}
  return {rows:[...map.values()].sort((a,b)=>a.d.localeCompare(b.d)||a.m.localeCompare(b.m)||a.v.localeCompare(b.v)),preview:{incoming:incoming.length,added,changed,duplicates:dupes,existingDuplicates:oldDupes,missing:[...original].filter(k=>!seen.has(k)).length}};
}
function previewImportServer(token,id){let t=stage_(token,id),items=read_('Stage_'+id,t.type==='farmers'?F:C);if(!items.length)throw Error('Empty import');return t.type==='farmers'?mergeFarmers_(read_('Farmer_Master',F),items).preview:{incoming:items.length}}
function commitImportServer(token,id){return lock_(()=>{let t=stage_(token,id),name=t.type==='farmers'?'Farmer_Master':'RSK_Contacts',h=t.type==='farmers'?F:C,old=sheet_(name),incoming=read_('Stage_'+id,h),items;if(!incoming.length)throw Error('Empty import');
if(t.type==='farmers'){items=mergeFarmers_(read_(name,F),incoming).rows}else{let category=t.category;if(!['MAO','RSK'].includes(category))throw Error('Select contact category');if(incoming.some(x=>!x.d||!x.m||!/^\d{10}$/.test(x.mobile)||(category==='RSK'&&!x.v)||(category==='MAO'&&(x.v||x.role!=='MAO'))||(category==='RSK'&&x.role!=='VAA')))throw Error('Invalid contact rows');let keep=read_(name,C).filter(x=>category==='MAO'? !/^mao$/i.test(x.role): /^mao$|^dao$|^ada$/i.test(x.role));items=[...keep,...incoming]}
let n=t.s.getLastRow()-1;if(n)t.s.getRange(2,1,n,h.length).clearContent();for(let i=0;i<items.length;i+=10000)write_(t.s,h,items.slice(i,i+10000),i+2);SpreadsheetApp.flush();if(t.s.getLastRow()!==items.length+1)throw Error('Merged row count mismatch');dirty_();let backup='Backup_'+name+'_'+Date.now();old.setName(backup);try{t.s.setName(name)}catch(e){old.setName(name);throw e}let count=items.length;PropertiesService.getScriptProperties().deleteProperty('stage:'+id);if(t.type==='farmers')PropertiesService.getScriptProperties().setProperty('LAST_IMPORT',new Date().toISOString());append_('Upload_History',HEAD.Upload_History,[{time:new Date().toISOString(),mobile:t.a.mobile,type:t.type,count}]);audit_(t.a.mobile,'import',t.type+': '+count);return {count,backup}})}
function cancelImport(token,id){let t=stage_(token,id);ss_().deleteSheet(t.s);PropertiesService.getScriptProperties().deleteProperty('stage:'+id)}
function getActivity(token){auth_(token,true);return read_('Activity_Log',HEAD.Activity_Log)}
function recordVisit(){lock_(()=>audit_('','visit','overview'))}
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
// Farmer list for a field follow-up status. Without a token (public view) mobile numbers are masked (last 4 digits shown) server-side. status: 'none' (not yet updated) | 'Under Process' | 'Unable to Complete' | 'Not Original' | 'Completed'
// size=0 returns all matches (for CSV, max 60000). Login required; officers see only their assigned areas.
function maskKeep_(v,keep){v=String(v||'');return v.length<=keep?'*'.repeat(v.length):'*'.repeat(v.length-keep)+v.slice(-keep)}
function maskName_(v){return String(v||'').split(/\s+/).filter(Boolean).map(w=>w[0]+'*'.repeat(Math.min(w.length-1,5))).join(' ')}
function maskText_(v){return String(v||'').replace(/\d{6,}/g,x=>maskKeep_(x,3))}
function followFarmers(token,status,d,m,v,q,page,size){return lock_(()=>{
  const pub=!token,a=pub?{admin:true,assigned:[]}:auth_(token,false);
  if(!['none','Under Process','Unable to Complete','Not Original','Completed'].includes(status))throw Error('Invalid status');
  ready_();
  const allowed=new Set(a.assigned.map(loc_)),cs=new Map(contacts_().map(c=>[loc_(c),c.v]));
  const blocks=read_('Area_Index',I).filter(r=>(a.admin||allowed.has(loc_(r)))&&(!d||r.d===d)&&(!m||r.m===m)).map(r=>[Number(r.start),Number(r.end)]);
  const merged=[];for(const b of blocks){const last=merged[merged.length-1];if(last&&last[1]+1===b[0])last[1]=b[1];else merged.push(b)}
  const sh=sheet_('Farmer_Master'),fb=feedback_(),nq=norm_(q),nv=norm_(v),ok=['Under Process','Unable to Complete','Not Original','Completed'],out=[],cache=new Map();
  for(const b of merged){
    const arr=sh.getRange(b[0],1,b[1]-b[0]+1,F.length).getDisplayValues();
    for(const x of arr){
      if(['approved','autoapproved'].includes(norm_(x[7]))||cat_(x[7])==='pending')continue;
      const f=fb[x[14]],st=f?f.status:'';
      if(st==='Completed'&&status!=='Completed')continue;
      if((ok.includes(st)?st:'none')!==status)continue;
      const lk=x[0]+'|'+x[1]+'|'+x[2];let vv=cache.get(lk);
      if(vv===undefined){vv=x[2];cache.set(lk,vv)}
      if(nv&&norm_(vv)!==nv)continue;
      if(nq&&!norm_(pub?x[4]+x[3]+maskKeep_(x[5],4)+vv:x[4]+x[3]+x[5]+vv).includes(nq))continue;
      out.push(pub?{d:x[0],m:x[1],v:vv,name:x[4],id:x[3],phone:maskKeep_(x[5],4),approval:x[7],status:st||'Not updated',fid:'',remarks:f?maskText_(f.remarks):'',time:f?f.time:'',by:maskKeep_(f?f.mobile:'',4)}
        :{d:x[0],m:x[1],v:vv,name:x[4],id:x[3],phone:x[5],approval:x[7],status:st||'Not updated',fid:f?f.id:'',remarks:f?f.remarks:'',time:f?f.time:'',by:f?f.mobile:''});
    }
  }
  const total=out.length,n=Number(size)||0,p=Math.max(0,Number(page)||0);
  return {total,rows:n?out.slice(p*n,p*n+n):out.slice(0,60000)};
})}

// JSON API so Index.html can be hosted outside Apps Script (GitHub Pages etc.). Deploy as Web app: Execute as Me, Access: Anyone.
function doPost(e){
  const API={overview,loginMobile,logoutMobile,officerData,saveOfficerFeedback,followFarmers,getActivity,recordVisit,stageFullImport,commitImportServer,cancelImport};
  let out;
  try{
    const req=JSON.parse(e.postData.contents);
    if(!Object.prototype.hasOwnProperty.call(API,req.fn))throw Error('Unknown function');
    const data=API[req.fn].apply(null,Array.isArray(req.args)?req.args:[]);
    out={ok:true,data:data===undefined?null:data};
  }catch(err){out={ok:false,error:String(err&&err.message||err)}}
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
