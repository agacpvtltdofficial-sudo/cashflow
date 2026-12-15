/******************************************************************
 * WORKROW BIZ ERP – MASTER SERVER (Google Apps Script, master Google Sheet se juda)
 * Yahan SIRF ye rehta hai: users, login sessions, plans, orders, activation keys, settings, logs.
 * Customers ka business data kabhi yahan nahi aata – wo unki apni Google Drive ki Google Sheet me jata hai.
 *
 * Setup (ek baar):
 *  1. Project Settings > Script properties me  ADMIN_PASSWORD  = apna admin password (kam se kam 10 akshar)
 *  2. Upar function list me  setup  chuniye > Run > permission Allow
 *  3. Deploy > New deployment > Web app · Execute as: Me · Who has access: Anyone > Deploy
 *  4. /exec wala URL app me daala jata hai.
 ******************************************************************/
const P = PropertiesService.getScriptProperties();
const TZ = 'Asia/Kolkata';
const DEFAULT_CLIENT_ID = '197998875849-cr615415drvodu3bieqv2v30bbpi1bt4.apps.googleusercontent.com';
const DEFAULT_APP_URL = 'https://agacpvtltdofficial-sudo.github.io/cashflow/bizerp/';
const SH = {
  Users:    ['email','name','picture','created','lastLogin','planId','planName','endDate','trialUsed','status','notes'],
  Sessions: ['tokenHash','email','deviceId','deviceName','created','expires','lastSeen'],
  Plans:    ['id','name','price','days','features','payLink','active','sort'],
  Orders:   ['orderId','email','name','planId','planName','amount','utr','status','created','decidedOn','licenseKey','note'],
  Licenses: ['key','planId','planName','days','email','status','created','usedBy','usedOn','note','orderId'],
  Settings: ['key','value','help'],
  Logs:     ['time','email','action','detail']
};
const SETTINGS_DEFAULT = [
  ['appName','Workrow Biz ERP','App ka naam (login screen par)'],
  ['ownerEmails','agacpvtltdofficial@gmail.com','Owner ki Google ID(s), comma se. Inko plan nahi chahiye, aur order ki email inhe jaati hai.'],
  ['trialDays','7','Naye user ko kitne din free (0 = koi trial nahi). Har email ko ek hi baar.'],
  ['graceDays','3','Plan khatam hone ke baad kitne din warning ke saath chalega'],
  ['maxDevices','3','Ek account kitne device par ek saath login'],
  ['upiId','','UPI ID (jaise name@okaxis)'],
  ['upiName','','UPI par dikhne wala naam'],
  ['qrUrl','','UPI QR image ka link (optional)'],
  ['supportPhone','','Support phone / WhatsApp'],
  ['supportEmail','','Support email'],
  ['announcement','','Login screen par ek line ki suchna (optional)'],
  ['maintenance','','Kuch likhenge to app band dikhega (owner ke alawa)'],
  ['googleClientId','','Google OAuth Web Client ID (khaali = default)'],
  ['adminOtp','yes','Admin login par email OTP (yes/no)'],
  ['appUrl',DEFAULT_APP_URL,'App ka link (emails me)']
];

/* ---------- sheet helpers ---------- */
function ss_(){ return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(n){ let s=ss_().getSheetByName(n); if(!s){ s=ss_().insertSheet(n); }
  if(s.getLastRow()<1){ s.getRange(1,1,s.getMaxRows(),Math.max(s.getMaxColumns(),SH[n].length)).setNumberFormat('@'); s.getRange(1,1,1,SH[n].length).setValues([SH[n]]).setFontWeight('bold'); s.setFrozenRows(1); } return s; }
function rows_(n){ const s=sheet_(n), v=s.getDataRange().getValues(), h=v.shift()||[]; return v.map((r,i)=>{ const o={_row:i+2}; h.forEach((k,j)=>o[k]=r[j]); return o; }); }
function find_(n,k,val){ val=String(val).toLowerCase(); return rows_(n).find(r=>String(r[k]).toLowerCase()===val); }
function add_(n,o){ sheet_(n).appendRow(SH[n].map(k=>o[k]===undefined?'':o[k])); }
function upd_(n,row,o){ const s=sheet_(n); const h=s.getRange(1,1,1,s.getLastColumn()).getValues()[0];
  h.forEach((k,j)=>{ if(o[k]!==undefined) s.getRange(row._row,j+1).setValue(o[k]); }); }
function setting_(k,def){ const c=CacheService.getScriptCache(); let all=c.get('settings');
  if(!all){ const o={}; rows_('Settings').forEach(r=>o[r.key]=r.value); all=JSON.stringify(o); c.put('settings',all,300); }
  const v=JSON.parse(all)[k]; return v===undefined||v===''?def:v; }
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function hex_(b){ return b.map(x=>('0'+(x&255).toString(16)).slice(-2)).join(''); }
function sha_(s){ return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s),Utilities.Charset.UTF_8)); }
function rand_(n){ let s=''; while(s.length<n) s+=Utilities.getUuid().replace(/-/g,''); return s.slice(0,n); }
function today_(){ return Utilities.formatDate(new Date(),TZ,'yyyy-MM-dd'); }
function now_(){ return Utilities.formatDate(new Date(),TZ,'yyyy-MM-dd HH:mm'); }
function dstr_(v){ if(!v) return ''; if(Object.prototype.toString.call(v)==='[object Date]') return Utilities.formatDate(v,TZ,'yyyy-MM-dd'); return String(v).slice(0,10); }
function addDays_(iso,d){ const t=new Date(iso+'T12:00:00'); t.setDate(t.getDate()+Number(d)); return Utilities.formatDate(t,TZ,'yyyy-MM-dd'); }
function diffDays_(a,b){ return Math.round((new Date(a+'T12:00:00')-new Date(b+'T12:00:00'))/864e5); }
function log_(email,action,detail){ try{ add_('Logs',{time:now_(),email:email||'',action,detail:String(detail||'').slice(0,300)}); }catch(e){} }
function owners_(){ return String(setting_('ownerEmails','')).toLowerCase().split(/[,\s]+/).filter(Boolean); }
function isOwner_(email){ return owners_().indexOf(String(email).toLowerCase())>=0; }
function clientId_(){ return String(setting_('googleClientId','')||DEFAULT_CLIENT_ID); }
function lock_(fn){ const l=LockService.getScriptLock(); l.waitLock(20000); try{ return fn(); } finally{ l.releaseLock(); } }
function plainEmail_(e){ return /^[^\s@]+@[^\s@]+\.[a-z]{2,}$/i.test(e||''); }

/* ---------- setup ---------- */
function setup(){
  Object.keys(SH).forEach(sheet_);
  if(!rows_('Plans').length){
    add_('Plans',{id:'m1',name:'Monthly',price:499,days:30,features:'Sab features · 1 mahina',payLink:'',active:'yes',sort:1});
    add_('Plans',{id:'m6',name:'6 Months',price:2499,days:182,features:'Sab features · 6 mahine',payLink:'',active:'yes',sort:2});
    add_('Plans',{id:'y1',name:'Yearly',price:3999,days:365,features:'Sab features · 1 saal · priority support',payLink:'',active:'yes',sort:3});
  }
  const have={}; rows_('Settings').forEach(r=>have[r.key]=1);
  SETTINGS_DEFAULT.forEach(s=>{ if(!have[s[0]]) add_('Settings',{key:s[0],value:s[1],help:s[2]}); });
  CacheService.getScriptCache().remove('settings');
  const pw=P.getProperty('ADMIN_PASSWORD');
  if(pw){ if(pw.length<10) throw new Error('ADMIN_PASSWORD kam se kam 10 akshar ka rakhiye'); const salt=rand_(16); P.setProperty('ADMIN_SALT',salt); P.setProperty('ADMIN_HASH',slow_(pw,salt)); P.deleteProperty('ADMIN_PASSWORD'); }
  if(!P.getProperty('ADMIN_HASH')) throw new Error('Pehle Script properties me ADMIN_PASSWORD daaliye, fir setup dobara Run kariye.');
  ScriptApp.getProjectTriggers().forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('daily').timeBased().everyDays(1).atHour(9).create();
  MailApp.getRemainingDailyQuota(); // email permission
  return 'Setup ho gaya';
}
function slow_(pw,salt){ let h=sha_(salt+':'+pw); for(let i=0;i<3000;i++) h=sha_(salt+':'+h); return h; }

/* ---------- router ---------- */
function doGet(){ return out_({ok:true,app:'Workrow Biz ERP server',time:now_()}); }
function doPost(e){
  let b={}; try{ b=JSON.parse(e.postData.contents||'{}'); }catch(x){ return out_({ok:false,error:'Bad request'}); }
  const A={config,auth,me,logout,logoutAll,order,activate,adminLogin,adminVerify,adminData,adminApprove,adminReject,adminGenKeys,adminKey,adminUser,adminSavePlans,adminSaveSettings};
  const f=A[b.action]; if(!f) return out_({ok:false,error:'Unknown action'});
  if(String(b.action).indexOf('admin')===0 && b.action!=='adminLogin' && b.action!=='adminVerify' && !adminOk_(b.adminToken)) return out_({ok:false,error:'Admin login expire ho gaya',relogin:true});
  try{ return out_(f(b)); }catch(err){ log_('', 'error:'+b.action, err && err.message); return out_({ok:false,error:'Server error: '+(err&&err.message||err)}); }
}

/* ---------- public ---------- */
function plans_(all){ return rows_('Plans').filter(p=>p.id!==''&&(all||String(p.active).toLowerCase()!=='no'))
  .sort((a,b)=>(+a.sort||0)-(+b.sort||0)).map(p=>({id:String(p.id),name:String(p.name),price:+p.price||0,days:+p.days||0,features:String(p.features||''),payLink:String(p.payLink||''),active:String(p.active||'yes'),sort:+p.sort||0})); }
function cfg_(){ return {appName:setting_('appName','Workrow Biz ERP'),plans:plans_(),upi:{id:setting_('upiId',''),name:setting_('upiName',''),qr:setting_('qrUrl','')},
  supportPhone:setting_('supportPhone',''),supportEmail:setting_('supportEmail',''),announcement:setting_('announcement',''),maintenance:setting_('maintenance',''),googleClientId:clientId_()}; }
function config(){ return {ok:true,config:cfg_()}; }

/* Google access token ko Google se hi verify karte hain (kis app ka token hai, kiski email hai) */
function verifyGoogle_(tok){
  if(!tok) throw new Error('Google token nahi mila');
  const r=UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?access_token='+encodeURIComponent(tok),{muteHttpExceptions:true});
  if(r.getResponseCode()!==200) return {error:'Google login verify nahi hua. Dobara try kariye.'};
  const t=JSON.parse(r.getContentText());
  if(String(t.aud||t.azp)!==clientId_()) return {error:'Ye Google login is app ka nahi hai'};
  if(!t.email || String(t.email_verified)!=='true') return {error:'Google email verified nahi hai'};
  let name='',picture='';
  try{ const u=UrlFetchApp.fetch('https://www.googleapis.com/oauth2/v3/userinfo',{headers:{Authorization:'Bearer '+tok},muteHttpExceptions:true}); if(u.getResponseCode()===200){ const j=JSON.parse(u.getContentText()); name=j.name||''; picture=j.picture||''; } }catch(e){}
  return {email:String(t.email).toLowerCase(),name,picture,scope:String(t.scope||'')};
}
function sub_(u){
  const email=String(u.email).toLowerCase();
  if(isOwner_(email)) return {state:'active',planId:'owner',planName:'Owner',end:'2099-12-31'};
  if(String(u.status)==='blocked') return {state:'blocked',planId:u.planId,planName:u.planName,end:dstr_(u.endDate)};
  const end=dstr_(u.endDate), t=today_();
  if(!end) return {state:'none',planId:'',planName:'',end:''};
  const left=diffDays_(end,t);
  if(left>=0) return {state:u.planId==='trial'?'trial':'active',planId:String(u.planId),planName:String(u.planName),end,left};
  const g=+setting_('graceDays',3)||0;
  if(-left<=g) return {state:'grace',planId:String(u.planId),planName:String(u.planName),end,graceLeft:g+left};
  return {state:'expired',planId:String(u.planId),planName:String(u.planName),end};
}
function devices_(email){ return rows_('Sessions').filter(s=>String(s.email).toLowerCase()===email && new Date(s.expires)>new Date())
  .map(s=>({deviceId:String(s.deviceId),deviceName:String(s.deviceName),lastSeen:String(s.lastSeen)})); }
function meOut_(u,extra){ const email=String(u.email).toLowerCase();
  return Object.assign({ok:true,email,name:String(u.name||''),picture:String(u.picture||''),sub:sub_(u),owner:isOwner_(email),devices:devices_(email),config:cfg_()},extra||{}); }
function session_(token){
  if(!token) return null; const h=sha_(token); const s=find_('Sessions','tokenHash',h); if(!s) return null;
  if(new Date(s.expires)<new Date()){ sheet_('Sessions').deleteRow(s._row); return null; }
  const u=find_('Users','email',s.email); if(!u) return null;
  const last=String(s.lastSeen||''); if(last.slice(0,13)!==now_().slice(0,13)){ const exp=new Date(); exp.setDate(exp.getDate()+60); upd_('Sessions',s,{lastSeen:now_(),expires:exp.toISOString()}); }
  return {u,s};
}
function auth(b){
  const g=verifyGoogle_(b.accessToken); if(g.error) return {ok:false,error:g.error};
  if(g.scope.indexOf('drive.file')<0) return {ok:false,error:'Google Drive permission (tick) zaroori hai'};
  return lock_(()=>{
    let u=find_('Users','email',g.email), fresh=false;
    if(!u){
      const td=+setting_('trialDays',7)||0, trialUsed=P.getProperty('trial:'+sha_(g.email));
      const o={email:g.email,name:g.name,picture:g.picture,created:now_(),lastLogin:now_(),planId:'',planName:'',endDate:'',trialUsed:'',status:'active',notes:''};
      if(td>0 && !trialUsed && !isOwner_(g.email)){ o.planId='trial'; o.planName='Free trial'; o.endDate=addDays_(today_(),td-1); o.trialUsed='yes'; P.setProperty('trial:'+sha_(g.email),'1'); }
      add_('Users',o); u=find_('Users','email',g.email); fresh=true; log_(g.email,'signup',o.planName||'no plan');
      notifyOwner_('Naya user: '+g.email,'Naya user aaya: '+g.name+' <'+g.email+'>\nPlan: '+(o.planName||'koi nahi'));
    } else upd_('Users',u,{name:g.name||u.name,picture:g.picture||u.picture,lastLogin:now_()});
    if(String(u.status)==='blocked') return {ok:false,error:'Ye account band hai. Seller se sampark kariye.'};
    // device limit
    const max=+setting_('maxDevices',3)||3, dev=String(b.deviceId||'').slice(0,60);
    let mine=rows_('Sessions').filter(s=>String(s.email).toLowerCase()===g.email && new Date(s.expires)>new Date());
    const same=mine.filter(s=>String(s.deviceId)===dev);
    same.sort((a,b)=>b._row-a._row).forEach(s=>sheet_('Sessions').deleteRow(s._row));
    mine=rows_('Sessions').filter(s=>String(s.email).toLowerCase()===g.email && new Date(s.expires)>new Date());
    if(mine.length>=max && !isOwner_(g.email)){
      if(!b.force) return {ok:false,code:'DEVICE_LIMIT',error:'Aapka account pehle se '+mine.length+' device par chalu hai (limit '+max+').'};
      mine.sort((a,b)=>String(a.lastSeen).localeCompare(String(b.lastSeen)));
      mine.slice(0,mine.length-max+1).sort((a,b)=>b._row-a._row).forEach(s=>sheet_('Sessions').deleteRow(s._row));
    }
    const token=rand_(48), exp=new Date(); exp.setDate(exp.getDate()+60);
    add_('Sessions',{tokenHash:sha_(token),email:g.email,deviceId:dev,deviceName:String(b.deviceName||'').slice(0,60),created:now_(),expires:exp.toISOString(),lastSeen:now_()});
    log_(g.email,'login',b.deviceName);
    u=find_('Users','email',g.email);
    return meOut_(u,{session:token,fresh});
  });
}
function me(b){ const x=session_(b.session); if(!x) return {ok:false,relogin:true,error:'Login expire ho gaya, dobara login kariye'}; return meOut_(x.u); }
function logout(b){ const s=find_('Sessions','tokenHash',sha_(b.session||'#')); if(s) sheet_('Sessions').deleteRow(s._row); return {ok:true}; }
function logoutAll(b){ const x=session_(b.session); if(!x) return {ok:true}; const e=String(x.u.email).toLowerCase();
  lock_(()=>rows_('Sessions').filter(s=>String(s.email).toLowerCase()===e).sort((a,b)=>b._row-a._row).forEach(s=>sheet_('Sessions').deleteRow(s._row))); return {ok:true}; }

function order(b){
  const x=session_(b.session); if(!x) return {ok:false,relogin:true,error:'Dobara login kariye'};
  const p=plans_().find(p=>p.id===String(b.planId)); if(!p) return {ok:false,error:'Plan nahi mila'};
  const utr=String(b.utr||'').replace(/\s/g,'').toUpperCase(); if(!/^[A-Z0-9]{6,30}$/.test(utr)) return {ok:false,error:'Sahi UTR likhiye'};
  return lock_(()=>{
    if(rows_('Orders').some(o=>String(o.utr).toUpperCase()===utr && o.status!=='rejected')) return {ok:false,error:'Ye UTR pehle se submit ho chuka hai'};
    const mineP=rows_('Orders').filter(o=>String(o.email).toLowerCase()===String(x.u.email).toLowerCase()&&o.status==='pending'); if(mineP.length>=3) return {ok:false,error:'Aapke 3 order pehle se pending hain. Seller ke check karne ka intezaar kariye.'};
    const id='OD'+Utilities.formatDate(new Date(),TZ,'yyMMddHHmmss')+rand_(3).toUpperCase();
    add_('Orders',{orderId:id,email:x.u.email,name:x.u.name,planId:p.id,planName:p.name,amount:+b.amount||p.price,utr,status:'pending',created:now_(),decidedOn:'',licenseKey:'',note:''});
    log_(x.u.email,'order',id+' '+p.name+' '+utr);
    notifyOwner_('Naya payment check kariye: '+p.name+' ₹'+(+b.amount||p.price),'User: '+x.u.name+' <'+x.u.email+'>\nPlan: '+p.name+' (₹'+p.price+')\nBheja: ₹'+(+b.amount||p.price)+'\nUTR: '+utr+'\nOrder: '+id+'\n\nBank/UPI app me UTR check karke Admin panel me Approve kariye.');
    return {ok:true,orderId:id};
  });
}
/* key format: WB-XXXX-XXXX-XXXX  (aakhri akshar checksum hai, galat type hone par turant pata chalta hai) */
const KA='ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
function keyCheck_(body){ let s=0; for(let i=0;i<body.length;i++) s=(s*31+KA.indexOf(body[i])+7)%KA.length; return KA[s]; }
function newKey_(){ let b=''; const r=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,rand_(32)); for(let i=0;i<11;i++) b+=KA[(r[i]&255)%KA.length]; const k=b+keyCheck_(b); return 'WB-'+k.slice(0,4)+'-'+k.slice(4,8)+'-'+k.slice(8,12); }
function keyValid_(k){ const m=/^WB-([A-Z2-9]{4})-([A-Z2-9]{4})-([A-Z2-9]{4})$/.exec(k); if(!m) return false; const s=m[1]+m[2]+m[3]; return keyCheck_(s.slice(0,11))===s[11]; }
function extend_(u,days,planId,planName){ const t=today_(), cur=dstr_(u.endDate); const base=cur&&cur>=t?addDays_(cur,1):t;
  const end=addDays_(base,(+days||0)-1); upd_('Users',u,{planId,planName,endDate:end,status:u.status==='blocked'?'blocked':'active'}); return end; }
function activate(b){
  const x=session_(b.session); if(!x) return {ok:false,relogin:true,error:'Dobara login kariye'};
  const email=String(x.u.email).toLowerCase(), c=CacheService.getScriptCache(), lk='kf:'+email;
  const fails=+c.get(lk)||0; if(fails>=5) return {ok:false,error:'5 baar galat key. 1 ghante baad try kariye.'};
  const key=String(b.key||'').trim().toUpperCase().replace(/\s/g,'');
  const bad=msg=>{ c.put(lk,String(fails+1),3600); log_(email,'key-fail',key); return {ok:false,error:msg+' ('+(4-fails)+' try baaki)'}; };
  if(!keyValid_(key)) return bad('Key galat hai, dhyan se dobara likhiye');
  return lock_(()=>{
    const L=find_('Licenses','key',key); if(!L) return bad('Ye key nahi mili');
    if(L.status!=='unused') return {ok:false,error:L.status==='used'?'Ye key pehle use ho chuki hai':'Ye key band (revoked) hai'};
    if(L.email && String(L.email).toLowerCase()!==email) return {ok:false,error:'Ye key kisi aur email ke liye hai'};
    const u=find_('Users','email',email);
    const end=extend_(u,+L.days,String(L.planId),String(L.planName));
    upd_('Licenses',L,{status:'used',usedBy:email,usedOn:now_()}); c.remove(lk); log_(email,'activate',key+' → '+end);
    return meOut_(find_('Users','email',email));
  });
}

/* ---------- admin ---------- */
function adminOk_(t){ return !!t && CacheService.getScriptCache().get('adm:'+sha_(t))==='1'; }
function adminLogin(b){
  const c=CacheService.getScriptCache(), f=+c.get('admfail')||0; if(f>=5) return {ok:false,error:'Bahut galat try. 15 minute baad.'};
  const h=P.getProperty('ADMIN_HASH'), salt=P.getProperty('ADMIN_SALT'); if(!h) return {ok:false,error:'Server setup baaki hai (setup run kariye)'};
  if(slow_(String(b.password||''),salt)!==h){ c.put('admfail',String(f+1),900); log_('admin','login-fail',''); return {ok:false,error:'Password galat'}; }
  c.remove('admfail');
  if(String(setting_('adminOtp','yes')).toLowerCase()==='yes'){
    const otp=String(Math.floor(100000+Math.random()*900000)); const id=rand_(24); c.put('admotp:'+id,JSON.stringify({otp,t:0}),600);
    MailApp.sendEmail(owners_()[0],'Admin login OTP: '+otp,'Workrow Biz ERP admin login ka OTP: '+otp+'\n10 minute tak valid. Agar aapne login nahi kiya to turant admin password badliye.');
    return {ok:true,otp:true,otpId:id,to:owners_()[0].replace(/(.{2}).*(@.*)/,'$1***$2')};
  }
  return {ok:true,adminToken:admToken_()};
}
function adminVerify(b){ const c=CacheService.getScriptCache(), k='admotp:'+String(b.otpId||''), x=JSON.parse(c.get(k)||'null');
  if(!x) return {ok:false,error:'OTP expire ho gaya, dobara login kariye'};
  if(String(b.otp||'').trim()!==x.otp){ x.t++; if(x.t>=5){ c.remove(k); return {ok:false,error:'5 galat OTP. Dobara login kariye.'}; } c.put(k,JSON.stringify(x),600); return {ok:false,error:'OTP galat'}; }
  c.remove(k); log_('admin','login',''); return {ok:true,adminToken:admToken_()}; }
function admToken_(){ const t=rand_(48); CacheService.getScriptCache().put('adm:'+sha_(t),'1',21600); return t; }
function adminData(){
  const users=rows_('Users').map(u=>{ const s=sub_(u); return {email:u.email,name:u.name,created:String(u.created),lastLogin:String(u.lastLogin),planName:u.planName,end:dstr_(u.endDate),state:s.state,status:u.status,notes:u.notes,devices:devices_(String(u.email).toLowerCase()).length}; });
  const orders=rows_('Orders').map(o=>{ const r=Object.assign({},o); delete r._row; r.created=String(o.created); r.decidedOn=String(o.decidedOn); return r; }).reverse();
  const keys=rows_('Licenses').map(l=>{ const r=Object.assign({},l); delete r._row; r.created=String(l.created); r.usedOn=String(l.usedOn); return r; }).reverse().slice(0,1000);
  const settings=rows_('Settings').map(s=>({key:s.key,value:String(s.value),help:String(s.help||'')}));
  const logs=rows_('Logs').slice(-200).reverse().map(l=>({time:String(l.time),email:l.email,action:l.action,detail:l.detail}));
  const t=today_(), act=users.filter(u=>u.state==='active'||u.state==='trial'||u.state==='grace').length;
  const rev=rows_('Orders').filter(o=>o.status==='approved').reduce((s,o)=>s+(+o.amount||0),0);
  const soon=users.filter(u=>u.end&&u.end>=t&&diffDays_(u.end,t)<=7&&u.state!=='blocked').length;
  return {ok:true,users,orders,keys,plans:plans_(true),settings,logs,stats:{users:users.length,active:act,pending:orders.filter(o=>o.status==='pending').length,revenue:rev,expiring:soon,unusedKeys:keys.filter(k=>k.status==='unused').length}};
}
function adminApprove(b){ return lock_(()=>{
  const o=find_('Orders','orderId',b.orderId); if(!o||o.status!=='pending') return {ok:false,error:'Order pending nahi hai'};
  const p=plans_(true).find(p=>p.id===String(o.planId)); if(!p) return {ok:false,error:'Plan nahi mila'};
  const u=find_('Users','email',o.email); if(!u) return {ok:false,error:'User nahi mila'};
  const key=newKey_(); add_('Licenses',{key,planId:p.id,planName:p.name,days:p.days,email:o.email,status:'used',created:now_(),usedBy:o.email,usedOn:now_(),note:'Order approve',orderId:o.orderId});
  const end=extend_(u,p.days,p.id,p.name);
  upd_('Orders',o,{status:'approved',decidedOn:now_(),licenseKey:key,note:b.note||''});
  mail_(o.email,'Aapka plan chalu ho gaya – '+p.name,'Namaste '+(o.name||'')+',\n\nAapka payment mil gaya. Plan "'+p.name+'" '+end+' tak chalu hai.\nApp kholiye: '+setting_('appUrl',DEFAULT_APP_URL)+'\n(Agar app khula hai to Account page par "Dobara check" dabaiye.)\n\nReceipt key: '+key+'\nDhanyawad!');
  log_(o.email,'approve',o.orderId+' → '+end); return {ok:true,end}; }); }
function adminReject(b){ return lock_(()=>{ const o=find_('Orders','orderId',b.orderId); if(!o||o.status!=='pending') return {ok:false,error:'Order pending nahi hai'};
  upd_('Orders',o,{status:'rejected',decidedOn:now_(),note:b.note||''});
  mail_(o.email,'Payment verify nahi hua','Namaste,\n\nOrder '+o.orderId+' (UTR '+o.utr+') ka payment hume nahi mila.'+(b.note?'\nKaaran: '+b.note:'')+'\nKripya sahi UTR ke saath dobara bhejiye ya support se baat kariye: '+setting_('supportPhone','')+' '+setting_('supportEmail',''));
  log_(o.email,'reject',o.orderId+' '+(b.note||'')); return {ok:true}; }); }
function adminGenKeys(b){
  const p=plans_(true).find(p=>p.id===String(b.planId)); const days=+b.days||(p&&p.days); if(!days) return {ok:false,error:'Plan ya days chuniye'};
  const n=Math.max(1,Math.min(500,+b.count||1)); const email=String(b.email||'').trim().toLowerCase(); if(email&&!plainEmail_(email)) return {ok:false,error:'Email sahi nahi'};
  const keys=[]; const rows=[]; const t=now_();
  for(let i=0;i<n;i++){ const k=newKey_(); keys.push(k); rows.push(SH.Licenses.map(c=>({key:k,planId:p?p.id:'custom',planName:p?p.name:(days+' days'),days,email,status:'unused',created:t,usedBy:'',usedOn:'',note:String(b.note||''),orderId:''})[c])); }
  lock_(()=>{ const s=sheet_('Licenses'); s.getRange(s.getLastRow()+1,1,rows.length,rows[0].length).setValues(rows); });
  if(email && b.sendEmail) mail_(email,'Aapki activation key','Namaste,\n\nAapki activation key: '+keys.join(', ')+'\nPlan: '+(p?p.name:'')+' ('+days+' din)\n\nApp kholiye: '+setting_('appUrl',DEFAULT_APP_URL)+'\nAccount > Activation key me daal kar Activate dabaiye.');
  log_('admin','genkeys',n+' x '+(p?p.name:days+'d')+(email?' for '+email:'')); return {ok:true,keys};
}
function adminKey(b){ return lock_(()=>{ const L=find_('Licenses','key',String(b.key||'').toUpperCase()); if(!L) return {ok:false,error:'Key nahi mili'};
  if(b.op==='revoke'){ if(L.status!=='unused') return {ok:false,error:'Sirf unused key band ho sakti hai'}; upd_('Licenses',L,{status:'revoked'}); }
  else if(b.op==='email'){ const to=String(b.email||L.email||'').toLowerCase(); if(!plainEmail_(to)) return {ok:false,error:'Email chahiye'}; mail_(to,'Aapki activation key','Activation key: '+L.key+'\nPlan: '+L.planName+' ('+L.days+' din)\nApp: '+setting_('appUrl',DEFAULT_APP_URL)); }
  log_('admin','key-'+b.op,L.key); return {ok:true}; }); }
function adminUser(b){ return lock_(()=>{ const u=find_('Users','email',b.email); if(!u) return {ok:false,error:'User nahi mila'};
  if(b.op==='extend'){ const end=extend_(u,+b.days||0,u.planId&&u.planId!=='trial'?u.planId:'manual',u.planName&&u.planId!=='trial'?u.planName:'Manual'); log_(u.email,'admin-extend',b.days+' → '+end); return {ok:true,end}; }
  if(b.op==='setEnd'){ if(!/^\d{4}-\d{2}-\d{2}$/.test(b.end||'')) return {ok:false,error:'Date YYYY-MM-DD'}; upd_('Users',u,{endDate:b.end,planId:u.planId||'manual',planName:u.planName||'Manual'}); log_(u.email,'admin-setend',b.end); return {ok:true}; }
  if(b.op==='block'||b.op==='unblock'){ upd_('Users',u,{status:b.op==='block'?'blocked':'active'}); if(b.op==='block') rows_('Sessions').filter(s=>String(s.email).toLowerCase()===String(u.email).toLowerCase()).sort((a,c)=>c._row-a._row).forEach(s=>sheet_('Sessions').deleteRow(s._row)); log_(u.email,'admin-'+b.op,''); return {ok:true}; }
  if(b.op==='logoutAll'){ rows_('Sessions').filter(s=>String(s.email).toLowerCase()===String(u.email).toLowerCase()).sort((a,c)=>c._row-a._row).forEach(s=>sheet_('Sessions').deleteRow(s._row)); return {ok:true}; }
  if(b.op==='note'){ upd_('Users',u,{notes:String(b.note||'')}); return {ok:true}; }
  return {ok:false,error:'Unknown op'}; }); }
function adminSavePlans(b){ const list=(b.plans||[]).filter(p=>p.id&&p.name); if(!list.length) return {ok:false,error:'Kam se kam ek plan'};
  const ids={}; for(const p of list){ if(ids[p.id]) return {ok:false,error:'Plan id do baar: '+p.id}; ids[p.id]=1; if(!(+p.days>0)) return {ok:false,error:p.name+': days sahi likhiye'}; }
  lock_(()=>{ const s=sheet_('Plans'); if(s.getLastRow()>1) s.getRange(2,1,s.getLastRow()-1,s.getLastColumn()).clearContent();
    const rows=list.map((p,i)=>SH.Plans.map(k=>k==='sort'?(p.sort||i+1):k==='price'||k==='days'?+p[k]||0:String(p[k]||'')));
    s.getRange(2,1,rows.length,rows[0].length).setValues(rows); });
  log_('admin','plans',list.length); return {ok:true}; }
function adminSaveSettings(b){ lock_(()=>{ const ex=rows_('Settings'); Object.keys(b.settings||{}).forEach(k=>{ const r=ex.find(x=>x.key===k); if(r) upd_('Settings',r,{value:String(b.settings[k])}); else add_('Settings',{key:k,value:String(b.settings[k]),help:''}); }); });
  CacheService.getScriptCache().remove('settings'); log_('admin','settings',Object.keys(b.settings||{}).join(',')); return {ok:true}; }

/* ---------- email ---------- */
function mail_(to,subj,body){ try{ if(MailApp.getRemainingDailyQuota()>3) MailApp.sendEmail({to,subject:subj,body,name:setting_('appName','Workrow Biz ERP')}); }catch(e){ log_(to,'mail-fail',e.message); } }
function notifyOwner_(subj,body){ const o=owners_()[0]; if(o) mail_(o,subj,body); }

/* ---------- daily: purane sessions saaf + expiry reminder (7/3/1 din) ---------- */
function daily(){
  const now=new Date(), s=sheet_('Sessions'), v=rows_('Sessions'); for(let i=v.length-1;i>=0;i--) if(new Date(v[i].expires)<now) s.deleteRow(v[i]._row);
  const t=today_(), url=setting_('appUrl',DEFAULT_APP_URL);
  rows_('Users').forEach(u=>{ const end=dstr_(u.endDate); if(!end||isOwner_(u.email)||u.status==='blocked') return; const d=diffDays_(end,t);
    if(d===7||d===3||d===1) mail_(u.email,'Aapka plan '+d+' din me khatam hoga','Namaste '+(u.name||'')+',\n\nAapka '+u.planName+' plan '+end+' ko khatam hoga. Kaam bina ruke chalta rahe, iske liye app me Account > Plan badhao se renew kariye.\n'+url+'\n\nAapka data aapki Google Drive me safe rehta hai.');
  });
}
