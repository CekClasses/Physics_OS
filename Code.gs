/* CeK Lock Kit v2 backend. Paste into Apps Script, run setup() once, then Deploy > Web app (edit the SAME deployment with "New version" later). */
var SP='Payments',SC='Courses',SA='Accounts',SK='Categories',SL='Points',SR='Requests',SH='Chat';
var HP=['ID','Time','Name','Email','Plan','Amount','UTR','Status','Code','Device','ActivatedAt','ExpiresAt','Notes','Product','Points'];
var HC=['Slug','Title','Subtitle','Free','Paid','FileId','Updated','Order','Category','Type','Status','P7','PL','Pts7','PtsL','About'];
var HA=['Email','Name','Code','Devices','Created'];
var HK=['Name','Order'];
var HL=['Time','Email','Delta','Reason','Ref'];
var HR=['ID','Time','Email','Name','Contact','Topic','Slide','Status','Note'];
var HM=['ID','Time','Email','From','Text'];
var HD={Payments:HP,Courses:HC,Accounts:HA,Categories:HK,Points:HL,Requests:HR,Chat:HM};
var READY_={};
function setup(){for(var n in HD)sh_(n);if(!rows_(SK).length)['Class 9','Class 10','Class 11','Class 12','JEE Main','JEE Advanced','NEET'].forEach(function(n,i){sh_(SK).appendRow([n,i+1])});Logger.log('Ready. Set ADMIN_PASS in Project Settings > Script properties, then deploy.')}

function P_(){return PropertiesService.getScriptProperties()}
function cfg_(){var p=P_().getProperties();return{p7:+(p.P7||49),pl:+(p.PL||99),pts7:p.PTS7===undefined?1:+p.PTS7,ptsl:p.PTSL===undefined?3:+p.PTSL,ptp:+(p.PTP||9),pk5:+(p.PK5||40),upi:p.UPI||'',pn:p.PN||'CeK Classes',wa:p.WA||'',email:(p.EMAIL||'').toLowerCase(),site:p.SITE||'',repo:p.GH_REPO||'',branch:p.GH_BRANCH||'main',htitle:p.HOME_TITLE||'Learn with CeK Classes',hsub:p.HOME_SUB||'Free previews in every course. Unlock what you need.'}}
function sh_(n){var h=HD[n],ss=SpreadsheetApp.getActiveSpreadsheet(),s=ss.getSheetByName(n);
 if(!s){s=ss.insertSheet(n);s.appendRow(h);s.setFrozenRows(1);if(n===SP)s.getRange('G:G').setNumberFormat('@');if(n===SR)s.getRange('E:E').setNumberFormat('@');READY_[n]=1;return s}
 if(!READY_[n]){var v=s.getDataRange().getValues(),w=v.length?v[0].length:0;for(var c=w;c<h.length;c++)s.getRange(1,c+1).setValue(h[c]);READY_[n]=1}return s}
function J_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function rows_(n){var h=HD[n],v=sh_(n).getDataRange().getValues(),o=[];for(var i=1;i<v.length;i++){var r={row:i+1};for(var j=0;j<h.length;j++){var x=v[i][j];r[h[j]]=x===undefined||x===null?'':x}o.push(r)}return o}
function set_(n,row,col,val){sh_(n).getRange(row,HD[n].indexOf(col)+1).setValue(val)}
function put_(n,r){var h=HD[n],a=h.map(function(k){return r[k]===undefined?'':r[k]});sh_(n).getRange(r.row,1,1,h.length).setValues([a])}
function add_(n,r){sh_(n).appendRow(HD[n].map(function(k){return r[k]===undefined?'':r[k]}))}
function lc_(s){return String(s||'').trim().toLowerCase()}
function alert_(sub,body){try{var c=cfg_();if(c.email)MailApp.sendEmail(c.email,sub,body)}catch(e){}}
function pay_(){return rows_(SP)}
function findPay_(id){var a=pay_();for(var i=0;i<a.length;i++)if(String(a[i].ID)===String(id))return a[i];return null}

/* ---------- products ---------- */
function num_(v,d){return v===''||v===null||v===undefined?d:+v}
function prod_(c,k){return{slug:c.Slug,title:c.Title,sub:c.Subtitle,free:+c.Free||0,paid:+c.Paid||0,order:+c.Order||0,cat:c.Category||'',type:c.Type||'Derivations',status:c.Status||'live',p7:num_(c.P7,k.p7),pl:num_(c.PL,k.pl),pts7:num_(c.Pts7,k.pts7),ptsl:num_(c.PtsL,k.ptsl),about:String(c.About||''),hasFile:!!c.FileId}}
function course_(slug){var a=rows_(SC);for(var i=0;i<a.length;i++)if(a[i].Slug===slug)return a[i];return null}
function catalog_(){var k=cfg_(),ck=rows_(SK).map(function(c){return{name:c.Name,order:+c.Order||0}}).sort(function(a,b){return a.order-b.order});
 return{ok:true,title:k.htitle,sub:k.hsub,cats:ck,items:rows_(SC).map(function(c){return prod_(c,k)}),ptp:k.ptp,pk5:k.pk5}}

/* ---------- accounts, points ---------- */
function mkAcc_(email,name,code,dev){add_(SA,{Email:lc_(email),Name:name,Code:code,Devices:dev||'',Created:Date.now()});return accByCode_(code)}
function accByCode_(code){code=String(code||'').trim().toUpperCase();if(!code)return null;var a=rows_(SA),i;for(i=0;i<a.length;i++)if(String(a[i].Code)===code)return a[i];
 var p=pay_();for(i=0;i<p.length;i++)if(p[i].Code&&String(p[i].Code)===code&&p[i].Status!=='Pending'&&p[i].Status!=='Rejected')return mkAcc_(p[i].Email,p[i].Name,code,p[i].Device);return null}
function accByEmail_(email){email=lc_(email);var a=rows_(SA),i;for(i=0;i<a.length;i++)if(lc_(a[i].Email)===email)return a[i];
 var p=pay_();for(i=0;i<p.length;i++)if(lc_(p[i].Email)===email&&p[i].Code&&p[i].Status==='Approved')return mkAcc_(p[i].Email,p[i].Name,String(p[i].Code),p[i].Device);return null}
function devOk_(acc,dev){var l=String(acc.Devices||'').split(',').filter(Boolean);if(l.indexOf(dev)>=0)return;l.push(dev);if(l.length>2)l=l.slice(-2);acc.Devices=l.join(',');set_(SA,acc.row,'Devices',acc.Devices)}
function balance_(email){email=lc_(email);var s=0,a=rows_(SL);for(var i=0;i<a.length;i++)if(lc_(a[i].Email)===email)s+=+a[i].Delta||0;return s}
function addPts_(email,delta,reason,ref){add_(SL,{Time:Date.now(),Email:lc_(email),Delta:delta,Reason:reason,Ref:ref||''})}
function me_(acc){var em=lc_(acc.Email),reqs=rows_(SR).filter(function(r){return lc_(r.Email)===em}).slice(-3).map(function(r){return{id:r.ID,topic:r.Topic,status:r.Status}}),
 led=rows_(SL).filter(function(r){return lc_(r.Email)===em}).slice(-5).reverse().map(function(r){return{t:r.Time,d:+r.Delta,why:r.Reason}});
 return{name:acc.Name,email:em,points:balance_(em),requests:reqs,ledger:led,admin:em===cfg_().email}}
function access_(email,slug){
 if(lc_(email)===cfg_().email)return{plan:'life',exp:0};
 var rows=pay_().filter(function(r){return lc_(r.Email)===lc_(email)&&r.Status==='Approved'&&r.Product!=='points'&&(r.Product===''||r.Product===slug)}),now=Date.now(),i,best=null,fresh=null,old=false;
 for(i=0;i<rows.length;i++){var r=rows[i];if(r.Plan==='life')return{plan:'life',exp:0};
  if(r.ActivatedAt){if(now<+r.ExpiresAt){if(!best||+r.ExpiresAt>best.exp)best={plan:'7d',exp:+r.ExpiresAt}}else old=true}else fresh=fresh||r}
 if(best)return best;
 if(fresh){var e=now+7*86400000;set_(SP,fresh.row,'ActivatedAt',now);set_(SP,fresh.row,'ExpiresAt',e);return{plan:'7d',exp:e}}
 return old?{expired:true}:null}

function doGet(e){
 var p=(e&&e.parameter)||{};
 if(p.page==='admin')return HtmlService.createHtmlOutputFromFile('admin').setTitle('CeK Admin');
 try{
  switch(p.a){
   case'config':return J_(config_(p));
   case'catalog':return J_(catalog_());
   case'submit':return J_(submit_(p));
   case'status':return J_(status_(p));
   case'content':return content_(p);
   case'me':return J_(auth_(p,function(acc){return{ok:true,me:me_(acc)}}));
   case'chat':return J_(auth_(p,function(acc){return chat_(p,acc)}));
   case'chatsend':return J_(auth_(p,function(acc){return chatSend_(p,acc)}));
   case'ask':return J_(auth_(p,function(acc){return ask_(p,acc)}));
  }
 }catch(err){return J_({ok:false,err:'Server error. Please try again.'})}
 return J_({ok:false,err:'CeK Lock Kit'});
}
function auth_(p,fn){var dev=String(p.dev||'').slice(0,64),acc=accByCode_(p.code);if(!acc||!dev)return{ok:false,err:'Please sign in with your code.',fatal:true};devOk_(acc,dev);return fn(acc)}
function config_(p){var c=cfg_(),o={ok:true,p7:c.p7,pl:c.pl,ptp:c.ptp,pk5:c.pk5,upi:c.upi,pn:c.pn,wa:c.wa,email:c.email};
 if(p.course){var cs=course_(String(p.course));if(cs){o.product=prod_(cs,c);var acc=p.code?accByCode_(p.code):null;o.bypass=!!(acc&&lc_(acc.Email)===c.email)}}return o}

/* ---------- payments ---------- */
function submit_(p){
 var name=String(p.name||'').trim().slice(0,80),email=lc_(p.email).slice(0,120),utr=String(p.utr||'').replace(/\s/g,''),plan=String(p.plan||''),prod=String(p.product||''),k=cfg_(),amt,pts=0;
 if(name.length<2)return{ok:false,err:'Enter the student name.'};
 if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email))return{ok:false,err:'Enter a valid email.'};
 if(!/^\d{12}$/.test(utr))return{ok:false,err:'UTR must be exactly 12 digits.'};
 if(prod==='points'){if(plan==='p1'){amt=k.ptp;pts=1}else if(plan==='p5'){amt=k.pk5;pts=5}else return{ok:false,err:'Choose a points pack.'}}
 else{var c=course_(prod);if(!c)return{ok:false,err:'Unknown product.'};var d=prod_(c,k);if(d.status!=='live')return{ok:false,err:'This is not open for purchase right now.'};
  if(plan==='life'){amt=d.pl;pts=d.ptsl}else{plan='7d';amt=d.p7;pts=d.pts7}if(!amt)return{ok:false,err:'This plan is not available.'}}
 if(+p.amount!==amt)return{ok:false,err:'Amount must be exactly \u20b9'+amt+' for this plan. Pay the exact amount shown.'};
 var cache=CacheService.getScriptCache(),ck='sub_'+email,n=+(cache.get(ck)||0);if(n>=6)return{ok:false,err:'Too many requests. Try again later or WhatsApp us.'};
 var lock=LockService.getScriptLock();lock.waitLock(20000);
 try{var a=pay_();for(var i=0;i<a.length;i++)if(String(a[i].UTR)===utr&&a[i].Status!=='Rejected')return{ok:false,err:'This UTR was already submitted. If it is yours, tap Check status or WhatsApp us.'};
  add_(SP,{ID:Utilities.getUuid().slice(0,8),Time:Date.now(),Name:name,Email:email,Plan:plan,Amount:amt,UTR:utr,Status:'Pending',Product:prod,Points:pts});cache.put(ck,String(n+1),86400)}finally{lock.releaseLock()}
 alert_('New payment to check: '+name+' ('+amt+')',name+' / '+email+'\nFor: '+(prod||'-')+' ('+plan+')\nAmount: '+amt+'\nUTR: '+utr+'\n\nCheck your bank statement, then approve in the dashboard.');
 return{ok:true,msg:'Received. We will approve it after checking the payment, usually within a few hours. Tap Check status later.'};
}
function status_(p){
 var utr=String(p.utr||'').replace(/\s/g,''),email=lc_(p.email),a=pay_();
 for(var i=0;i<a.length;i++){var r=a[i];if(String(r.UTR)===utr&&lc_(r.Email)===email){
  if(r.Status==='Approved')return{ok:true,status:'Approved',code:String(r.Code),msg:'Approved'};
  if(r.Status==='Rejected')return{ok:true,status:'Rejected',msg:'We could not match this payment. Check the UTR and amount, or WhatsApp us.'};
  if(r.Status==='Revoked')return{ok:true,status:'Revoked',msg:'This access was removed. WhatsApp us.'};
  return{ok:true,status:'Pending',msg:'Still waiting for approval. Please check again later.'}}}
 return{ok:false,err:'No payment found for this UTR and email.'};
}
function code_(){var A='ABCDEFGHJKLMNPQRSTUVWXYZ23456789',h=(Utilities.getUuid()+Utilities.getUuid()).replace(/-/g,''),s='';for(var i=0;i<10;i++)s+=A.charAt(parseInt(h.substr(i*2,2),16)%32);return'CEK-'+s.slice(0,5)+'-'+s.slice(5)}
function content_(p){
 var cache=CacheService.getScriptCache(),dev=String(p.dev||'').slice(0,64),code=String(p.code||'').trim().toUpperCase(),slug=String(p.course||''),bk='bad_'+dev;
 if(!dev||!code)return J_({ok:false,err:'Enter your code.'});
 if(+(cache.get(bk)||0)>=6)return J_({ok:false,err:'Too many wrong tries. Wait 10 minutes.'});
 var lock=LockService.getScriptLock();lock.waitLock(20000);var acc,ac,me,cs;
 try{acc=accByCode_(code);if(!acc){cache.put(bk,String(+(cache.get(bk)||0)+1),600);return J_({ok:false,err:'Wrong code.'})}
  devOk_(acc,dev);me=me_(acc);cs=course_(slug);if(!cs)return J_({ok:false,err:'Course not found.',me:me});
  if((cs.Status||'live')!=='live'&&!me.admin)return J_({ok:false,err:'This content is being updated. Back soon.',updating:true,me:me});
  ac=access_(acc.Email,slug)}finally{lock.releaseLock()}
 if(!ac)return J_({ok:false,notbought:true,err:'This is not in your account yet. Choose a plan below.',me:me});
 if(ac.expired)return J_({ok:false,notbought:true,err:'Your 7-day pass for this has ended. Buy again to continue.',me:me});
 if(!cs.FileId)return J_({ok:false,err:'Content is not uploaded yet.',me:me});
 var raw=DriveApp.getFileById(cs.FileId).getBlob().getDataAsString();
 return ContentService.createTextOutput('{"ok":true,"plan":'+JSON.stringify(ac.plan)+',"expires":'+(+ac.exp||0)+',"me":'+JSON.stringify(me)+',"payload":'+raw+'}').setMimeType(ContentService.MimeType.JSON);
}

/* ---------- chat and @teacher ---------- */
function purge_(){var s=sh_(SH),v=s.getDataRange().getValues(),cut=Date.now()-86400000;for(var i=v.length-1;i>=1;i--)if(+v[i][1]<cut)s.deleteRow(i+1)}
function msg_(email,from,text){var t=Date.now();add_(SH,{ID:t*10+Math.floor(Math.random()*10),Time:t,Email:lc_(email),From:from,Text:String(text).slice(0,500)})}
function chat_(p,acc){var since=+p.since||0,em=lc_(acc.Email),m=rows_(SH).filter(function(r){return lc_(r.Email)===em&&+r.ID>since}).map(function(r){return{id:+r.ID,from:r.From,text:r.Text,t:+r.Time}});return{ok:true,msgs:m,me:me_(acc)}}
function chatSend_(p,acc){
 var text=String(p.text||'').trim().slice(0,500);if(!text)return{ok:false,err:'Type a message.'};
 var cache=CacheService.getScriptCache(),k='cm_'+lc_(acc.Email),n=+(cache.get(k)||0);if(n>=20)return{ok:false,err:'Slow down a little.'};cache.put(k,String(n+1),60);
 purge_();msg_(acc.Email,'student',text);
 if(!cache.get('al_'+lc_(acc.Email))){cache.put('al_'+lc_(acc.Email),'1',1800);alert_('New chat message from '+acc.Name,acc.Name+' ('+acc.Email+'):\n'+text+'\n\nReply in the dashboard, Chats tab.')}
 return{ok:true,ask:/@teacher/i.test(text)};
}
function ask_(p,acc){
 var contact=String(p.contact||'').trim(),topic=String(p.topic||'').trim().slice(0,200),slide=String(p.slide||'').slice(0,100),em=lc_(acc.Email);
 if(!/^[+\d][\d\s-]{7,15}$/.test(contact))return{ok:false,err:'Enter a phone number we can call or WhatsApp.'};
 if(topic.length<3)return{ok:false,err:'Say what you need help with.'};
 var lock=LockService.getScriptLock();lock.waitLock(20000);var id;
 try{var open=rows_(SR).filter(function(r){return lc_(r.Email)===em&&r.Status==='Pending'});if(open.length>=3)return{ok:false,err:'You already have 3 open requests. Please wait for a teacher to reach you.'};
  if(balance_(em)<1)return{ok:false,needPoints:true,err:'You need 1 point for a teacher. Buy points in the Points tab.'};
  id=Utilities.getUuid().slice(0,8);add_(SR,{ID:id,Time:Date.now(),Email:em,Name:acc.Name,Contact:contact,Topic:topic,Slide:slide,Status:'Pending'});addPts_(em,-1,'teacher request',id);
  msg_(em,'system','Request sent. A CeK teacher will contact you on '+contact+'. 1 point is held for it.')}finally{lock.releaseLock()}
 alert_('Teacher request from '+acc.Name,acc.Name+' ('+em+')\nContact: '+contact+'\nSlide: '+slide+'\nTopic: '+topic+'\n\nOpen the dashboard, Requests tab.');
 return{ok:true,me:me_(acc)};
}

/* ---------- admin ---------- */
function adminCall(pass,action,a){var r=adminCall_(pass,action,a);try{return JSON.parse(JSON.stringify(r))}catch(e){return{ok:false,err:'Could not read the result: '+e.message}}}
function adminCall_(pass,action,a){
 var cache=CacheService.getScriptCache(),f=+(cache.get('adm_fail')||0),real=P_().getProperty('ADMIN_PASS');
 if(f>=5)return{ok:false,err:'Too many wrong passwords. Wait 15 minutes.'};
 if(!real||pass!==real){cache.put('adm_fail',String(f+1),900);return{ok:false,err:'Wrong password.'}}
 cache.remove('adm_fail');a=a||{};
 try{
  switch(action){
   case'list':return list_();
   case'approve':return approve_(a.id);
   case'reject':return setPay_(a.id,'Rejected');
   case'revoke':return setPay_(a.id,'Revoked');
   case'extend':{var r=findPay_(a.id);if(!r||!r.ActivatedAt||r.Plan!=='7d')return{ok:false,err:'Only a used 7-day pass can be extended.'};set_(SP,r.row,'ExpiresAt',Math.max(Date.now(),+r.ExpiresAt)+(+a.days||7)*86400000);return{ok:true}}
   case'resetDevices':{var ac=accByEmail_(a.email);if(!ac)return{ok:false,err:'Not found'};set_(SA,ac.row,'Devices','');return{ok:true}}
   case'adjust':{var d=+a.delta;if(!d||!accByEmail_(a.email))return{ok:false,err:'Enter a number and a known student.'};addPts_(a.email,d,String(a.reason||'admin adjustment'),'');return{ok:true}}
   case'testCode':return testCode_();
   case'reqDone':return reqEnd_(a.id,'Done');
   case'reqCancel':return reqEnd_(a.id,'Cancelled');
   case'threads':return{ok:true,threads:threads_()};
   case'thread':return{ok:true,msgs:rows_(SH).filter(function(r){return lc_(r.Email)===lc_(a.email)}).map(function(r){return{id:+r.ID,from:r.From,text:r.Text,t:+r.Time}})};
   case'reply':{if(!String(a.text||'').trim())return{ok:false,err:'Type a reply.'};msg_(a.email,'admin',a.text);return{ok:true}}
   case'closeChat':{var s=sh_(SH),v=s.getDataRange().getValues();for(var i=v.length-1;i>=1;i--)if(lc_(v[i][2])===lc_(a.email))s.deleteRow(i+1);return{ok:true}}
   case'settings':return settings_(a);
   case'publish':return publish_(a);
   case'courseSave':return courseSave_(a);
   case'courseAdd':return courseAdd_(a);
   case'courseDelete':{var c=course_(a.slug);if(!c)return{ok:false,err:'Not found'};sh_(SC).deleteRow(c.row);return{ok:true}}
   case'catSave':return catSave_(a);
   case'home':ghHome_();return{ok:true};
   case'qr':gh_('qr.png',String(a.b64||''),'Update QR');return{ok:true};
  }
 }catch(err){return{ok:false,err:String(err.message||err)}}
 return{ok:false,err:'Unknown action'};
}
function setPay_(id,st){var r=findPay_(id);if(!r)return{ok:false,err:'Not found'};set_(SP,r.row,'Status',st);return{ok:true}}
function threads_(){var m={},a=rows_(SH);a.forEach(function(r){var e=lc_(r.Email),t=m[e]||(m[e]={email:e,count:0,last:'',from:'',t:0});t.count++;t.last=r.Text;t.from=r.From;t.t=+r.Time});
 var o=[];for(var e in m){var ac=accByEmail_(e);m[e].name=ac?ac.Name:e;o.push(m[e])}return o.sort(function(x,y){return y.t-x.t})}
function testCode_(){var em=cfg_().email;if(!em)return{ok:false,err:'Save your email in Settings first.'};var ac=accByEmail_(em)||mkAcc_(em,'CeK Admin',code_(),'');return{ok:true,code:String(ac.Code)}}
function reqEnd_(id,st){var r=null,a=rows_(SR);for(var i=0;i<a.length;i++)if(String(a[i].ID)===String(id))r=a[i];if(!r||r.Status!=='Pending')return{ok:false,err:'Already closed or not found.'};
 set_(SR,r.row,'Status',st);if(st==='Cancelled'){addPts_(r.Email,1,'refund',r.ID);msg_(r.Email,'system','Your teacher request was cancelled. 1 point was returned.')}else msg_(r.Email,'system','Your teacher request is marked done. Thank you!');return{ok:true}}
function list_(){
 var k=cfg_(),p=pay_().reverse(),sum=0,act=0,pend=0,cs=rows_(SC);
 p.forEach(function(r){if(r.Status==='Approved'){sum+=+r.Amount||0;if(r.ActivatedAt)act++}if(r.Status==='Pending')pend++;r.Device=r.Device?'set':'';r.Code=r.Code?String(r.Code):''});
 var bal={};rows_(SL).forEach(function(r){var e=lc_(r.Email);bal[e]=(bal[e]||0)+(+r.Delta||0)});
 var accs=rows_(SA).map(function(x){return{email:lc_(x.Email),name:x.Name,code:String(x.Code),devices:String(x.Devices||'').split(',').filter(Boolean).length,points:bal[lc_(x.Email)]||0}});
 var reqs=rows_(SR).reverse();
 return{ok:true,payments:p,courses:cs.map(function(c){var d=prod_(c,k);d.raw={P7:c.P7,PL:c.PL,Pts7:c.Pts7,PtsL:c.PtsL};return d}),cats:rows_(SK).map(function(c){return{name:c.Name,order:+c.Order||0}}),accounts:accs,requests:reqs,
  stats:{collected:sum,pending:pend,active:act,requests:reqs.filter(function(r){return r.Status==='Pending'}).length},
  settings:{p7:k.p7,pl:k.pl,pts7:k.pts7,ptsl:k.ptsl,ptp:k.ptp,pk5:k.pk5,upi:k.upi,pn:k.pn,wa:k.wa,email:k.email,site:k.site,repo:k.repo,branch:k.branch,htitle:k.htitle,hsub:k.hsub,tokenSet:!!P_().getProperty('GH_TOKEN')}};
}
function approve_(id){
 var lock=LockService.getScriptLock();lock.waitLock(20000);var r,acc;
 try{r=findPay_(id);if(!r)return{ok:false,err:'Not found'};if(r.Status==='Approved')return{ok:true,code:String(r.Code)};
  acc=accByEmail_(r.Email);if(!acc)acc=mkAcc_(r.Email,r.Name,code_(),'');
  set_(SP,r.row,'Status','Approved');set_(SP,r.row,'Code',String(acc.Code));
  var pts=+r.Points||0;if(pts>0)addPts_(r.Email,pts,r.Product==='points'?'bought points':'bonus',r.ID)}finally{lock.releaseLock()}
 var c=cfg_(),sent=true,link=r.Product&&r.Product!=='points'?c.site+r.Product+'.html':c.site,what=r.Product==='points'?(r.Points+' help points'):(r.Plan==='life'?'lifetime access':'7-day access (starts when you first open it)');
 try{MailApp.sendEmail({to:r.Email,subject:'Your CeK access code',name:'CeK Classes',replyTo:c.email,body:'Hi '+r.Name+',\n\nYour payment is confirmed: '+what+'.\n\nYour code: '+acc.Code+'\n(One code for all your CeK courses. It works on 2 devices.)\n\nOpen: '+link+'\nGo to a locked page and type the code under "Already have a code?".\n\nQuestions? WhatsApp '+c.wa+'.\n\nCeK Classes'})}catch(e){sent=false}
 return{ok:true,code:String(acc.Code),emailed:sent};
}
function settings_(a){
 var m={upi:'UPI',pn:'PN',wa:'WA',email:'EMAIL',p7:'P7',pl:'PL',pts7:'PTS7',ptsl:'PTSL',ptp:'PTP',pk5:'PK5',site:'SITE',repo:'GH_REPO',branch:'GH_BRANCH',token:'GH_TOKEN',htitle:'HOME_TITLE',hsub:'HOME_SUB'},nums={p7:1,pl:1,pts7:1,ptsl:1,ptp:1,pk5:1},p=P_();
 for(var k in m){if(a[k]!==undefined&&String(a[k]).trim()!==''){var v=String(a[k]).trim();if(nums[k]&&!/^\d+$/.test(v))return{ok:false,err:'Prices and points must be whole numbers'};if(k==='repo'&&!/^[\w.-]+\/[\w.-]+$/.test(v))return{ok:false,err:'Repo must look like owner/name'};if(k==='site'&&v.slice(-1)!=='/')v+='/';p.setProperty(m[k],v)}}
 return{ok:true};
}
function gh_(path,b64,msg){
 var c=cfg_(),tok=P_().getProperty('GH_TOKEN');if(!tok||!c.repo)throw new Error('Set the GitHub repo and token in Settings first.');
 var url='https://api.github.com/repos/'+c.repo+'/contents/'+path,h={Authorization:'Bearer '+tok,Accept:'application/vnd.github+json','X-GitHub-Api-Version':'2022-11-28'};
 var g=UrlFetchApp.fetch(url+'?ref='+encodeURIComponent(c.branch),{headers:h,muteHttpExceptions:true}),body={message:msg,content:b64,branch:c.branch};
 if(g.getResponseCode()===200)body.sha=JSON.parse(g.getContentText()).sha;
 var r=UrlFetchApp.fetch(url,{method:'put',contentType:'application/json',headers:h,payload:JSON.stringify(body),muteHttpExceptions:true});
 if(r.getResponseCode()>=300)throw new Error('GitHub said '+r.getResponseCode()+': '+r.getContentText().slice(0,160));
}
function ghHome_(){gh_('index.html',Utilities.base64Encode(Utilities.newBlob(home_()).getBytes()),'Update home page')}
var META_={category:'Category',type:'Type',p7:'P7',pl:'PL',pts7:'Pts7',ptsl:'PtsL',about:'About',title:'Title',subtitle:'Subtitle'};
function publish_(a){
 var slug=String(a.slug||'');if(!/^[a-z0-9][a-z0-9-]{2,39}$/.test(slug)||slug==='index'||slug==='admin')return{ok:false,err:'Page name: 3 to 40 letters, digits or dashes.'};
 if(!a.publicHtml||!a.payload)return{ok:false,err:'Missing course data.'};
 JSON.parse(a.payload);
 var pub=String(a.publicHtml).split('__CEK_API__').join(ScriptApp.getService().getUrl()).split('__CEK_COURSE__').join(slug),ex=course_(slug),fid;
 if(ex&&ex.FileId){fid=ex.FileId;DriveApp.getFileById(fid).setContent(a.payload)}else fid=DriveApp.createFile('cek-private-'+slug+'.json',a.payload).getId();
 var r=ex||{Slug:slug,Status:'live',Type:'Derivations',Order:rows_(SC).length+1};
 r.FileId=fid;r.Free=+a.free||0;r.Paid=+a.paid||0;r.Updated=Date.now();
 for(var k in META_)if(a[k]!==undefined&&(!ex||String(a[k])!==''||k==='about'))r[META_[k]]=a[k];
 if(!r.Title)r.Title=slug;
 if(ex)put_(SC,r);else add_(SC,r);
 gh_(slug+'.html',Utilities.base64Encode(Utilities.newBlob(pub).getBytes()),'Publish '+slug);
 ghHome_();
 return{ok:true,url:cfg_().site+slug+'.html'};
}
var EDIT_={Title:1,Subtitle:1,Category:1,Type:1,Status:1,P7:1,PL:1,Pts7:1,PtsL:1,Order:1,About:1};
function courseSave_(a){var c=course_(a.slug);if(!c)return{ok:false,err:'Not found'};
 if(a.Status&&['live','paused','soon'].indexOf(a.Status)<0)return{ok:false,err:'Bad status'};
 for(var k in EDIT_)if(a[k]!==undefined)c[k]=a[k];put_(SC,c);return{ok:true}}
function courseAdd_(a){var slug=String(a.slug||'');if(!/^[a-z0-9][a-z0-9-]{2,39}$/.test(slug)||slug==='index'||slug==='admin')return{ok:false,err:'Page name: 3 to 40 letters, digits or dashes.'};
 if(course_(slug))return{ok:false,err:'That page name exists.'};
 add_(SC,{Slug:slug,Title:a.title||slug,Subtitle:a.subtitle||'',Free:0,Paid:0,FileId:'',Updated:Date.now(),Order:rows_(SC).length+1,Category:a.category||'',Type:a.type||'Derivations',Status:'soon'});return{ok:true}}
function catSave_(a){var s=sh_(SK),v=s.getDataRange().getValues();for(var i=v.length;i>=2;i--)s.deleteRow(i);(a.cats||[]).forEach(function(c,i){var n=String(c.name||'').trim();if(n)s.appendRow([n,+c.order||i+1])});return{ok:true}}

/* ---------- home page: small static shell that draws itself from the live catalog ---------- */
function home_(){
 return'<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>CeK Classes</title><link href="https://fonts.googleapis.com/css2?family=Figtree:wght@400&family=Nunito:wght@800&display=swap" rel="stylesheet"><style>'+
 ':root{--bg:#0d0d0f;--pn:#151518;--ink:#ececee;--mut:#9a9aa6;--ln:#2a2a31;--acc:#ff3b46}:root[data-theme=day]{--bg:#fff;--pn:#f5f5f7;--ink:#161616;--mut:#666;--ln:#e2e2e6;--acc:#E50914}'+
 '*{box-sizing:border-box;margin:0}body{background:var(--bg);color:var(--ink);font:400 17px/1.5 Figtree,system-ui,sans-serif;min-height:100vh}main{max-width:1120px;margin:auto;padding:28px 18px 56px}header{display:flex;justify-content:space-between;align-items:center;margin-bottom:34px}'+
 '.logo{font:800 32px/1 Nunito,sans-serif;color:#080808;background:#fff;border-radius:14px;padding:8px 16px 10px}.logo i{font-style:normal;color:#E50914}button{font:400 15px Figtree,sans-serif;color:var(--ink);background:none;border:2px solid var(--ink);border-radius:30px;padding:7px 15px;cursor:pointer}'+
 'h1{font:800 clamp(28px,5vw,46px)/1.15 Nunito,sans-serif}h2{font:800 22px/1.25 Nunito,sans-serif;margin:34px 0 14px}h3{font:800 20px/1.25 Nunito,sans-serif}.sub{color:var(--mut);margin:8px 0 0}.tag{font:400 13px ui-monospace,Menlo,monospace;color:var(--acc);margin-bottom:6px}.sb{color:var(--mut);margin:8px 0 18px}'+
 '.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(260px,1fr));gap:16px}.card{display:flex;flex-direction:column;background:var(--pn);border:1px solid var(--ln);border-radius:18px;padding:20px;color:inherit;text-decoration:none;transition:transform .2s,border-color .2s}a.card:hover{transform:translateY(-4px);border-color:var(--acc)}.card.off{opacity:.6}.go{margin-top:auto;color:var(--acc);font-size:15px}#m{color:var(--mut);margin-top:30px}</style></head><body><main>'+
 '<header><div class="logo">CeK<i>.</i></div><button id="t">Day mode</button></header><h1 id="h">CeK Classes</h1><p class="sub" id="s"></p><div id="g"><p id="m">Loading...</p></div></main>'+
 '<script>var API="'+ScriptApp.getService().getUrl()+'",r=document.documentElement,b=document.getElementById("t"),v="night";function set(x){r.dataset.theme=x;b.textContent=x==="day"?"Night mode":"Day mode"}try{v=localStorage.getItem("cek-home-theme")||v}catch(e){}set(v);b.onclick=function(){v=v==="day"?"night":"day";set(v);try{localStorage.setItem("cek-home-theme",v)}catch(e){}};'+
 'function E(s){return String(s==null?"":s).replace(/[&<>"]/g,function(c){return{"&":"&amp;","<":"&lt;",">":"&gt;","\\"":"&quot;"}[c]})}'+
 'function draw(c){document.getElementById("h").textContent=c.title;document.getElementById("s").textContent=c.sub;var by={},names=c.cats.map(function(x){return x.name}),h="";c.items.forEach(function(i){var k=names.indexOf(i.cat)<0?"Other":i.cat;(by[k]=by[k]||[]).push(i)});if(by.Other)names.push("Other");'+
 'names.forEach(function(n){var l=by[n];if(!l)return;l.sort(function(a,b){return a.order-b.order});h+="<h2>"+E(n)+"</h2><div class=grid>"+l.map(function(i){var live=i.status==="live"&&i.hasFile,pr=i.paid>0?"From \\u20b9"+Math.min.apply(null,[i.p7,i.pl].filter(function(x){return x>0}))+" \\u00b7 "+i.free+" free":"",t="<p class=tag>// "+E(i.type)+"</p><h3>"+E(i.title)+"</h3><p class=sb>"+E(i.sub)+"</p>";'+
 'return live?"<a class=card href=\\""+E(i.slug)+".html\\">"+t+"<span class=go>"+E(pr||"Open")+" \\u2192</span></a>":"<div class=\\"card off\\">"+t+"<span class=go>"+(i.status==="soon"?"Coming soon":"Updating soon")+"</span></div>"}).join("")+"</div>"});document.getElementById("g").innerHTML=h||"<p id=m>Courses are coming soon.</p>"}'+
 'try{var c0=JSON.parse(localStorage.getItem("cek-cat")||"null");if(c0)draw(c0)}catch(e){}fetch(API+"?a=catalog").then(function(x){return x.json()}).then(function(c){if(!c.ok)return;draw(c);try{localStorage.setItem("cek-cat",JSON.stringify(c))}catch(e){}}).catch(function(){if(!document.querySelector(".grid"))document.getElementById("m").textContent="Could not load. Check your internet and refresh."})</script></body></html>';
}

/* Run this by hand in the Apps Script editor if the admin page says "Too many wrong passwords". */
function unlockAdmin(){CacheService.getScriptCache().remove('adm_fail');Logger.log('Admin lock cleared.')}
