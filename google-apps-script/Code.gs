// K-9 shared report system v2.0
// Install in a spreadsheet-bound Apps Script project. Only Netlify may call the web app using API_TOKEN.
const DATA = {
  ops: {sheet:'Schedules',cols:['id','rev','deleted','date','time','site','dogs','status','note','originalPlan','confirmedAt','updatedAt','updatedBy']},
  live:{sheet:'LiveDetection',cols:['id','rev','deleted','date','odor','weight','amount','result','note','updatedAt','updatedBy']},
  training:{sheet:'Training',cols:['id','rev','deleted','date','odor','dogs','result','note','updatedAt','updatedBy']},
  health:{sheet:'Health',cols:['id','rev','deleted','date','dogs','exam','result','note','updatedAt','updatedBy']},
  care:{sheet:'Care',cols:['id','rev','deleted','date','end','dogs','care','note','updatedAt','updatedBy']}
};
const MASTER={dogs:'Dogs',sites:'Sites'};
const USERS=['email','role','active','googleSub'];
const AUDIT=['timestamp','actor','action','kind','recordId','revision','beforeJSON','afterJSON'];
function generateApiToken(){
 const props=PropertiesService.getScriptProperties();
 if(!props.getProperty('API_TOKEN'))props.setProperty('API_TOKEN',Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,''));
 Logger.log('API_TOKEN พร้อมแล้ว เปิด Project settings > Script properties เพื่อคัดลอก (ไม่พิมพ์ค่า token ใน log)');
}
function setupK9(){
  const props=PropertiesService.getScriptProperties(), token=props.getProperty('API_TOKEN'), admin=String(props.getProperty('ADMIN_EMAIL')||'').trim().toLowerCase();
  if(!token||token.length<32||!/^\S+@\S+\.\S+$/.test(admin))throw new Error('ตั้ง Script properties: API_TOKEN (อย่างน้อย 32 ตัวอักษร) และ ADMIN_EMAIL ก่อน');
  const ss=SpreadsheetApp.getActiveSpreadsheet(); if(!ss)throw new Error('เปิด Apps Script จาก Google Sheet ที่ต้องการ');
  props.setProperty('SPREADSHEET_ID',ss.getId());
  Object.keys(DATA).forEach(k=>ensureTab_(ss,DATA[k].sheet,DATA[k].cols));
  Object.keys(MASTER).forEach(k=>ensureTab_(ss,MASTER[k],['name','active','rev']));
  const u=ensureTab_(ss,'Users',USERS);ensureTab_(ss,'Audit',AUDIT);
  const list=readRows_(u,USERS);
  if(!list.some(r=>normEmail_(r.email)===admin))writeRow_(u,USERS,[admin,'ADMIN','TRUE','']);
  ss.setSpreadsheetTimeZone('Asia/Bangkok');
  Logger.log('ตั้งค่าฐานข้อมูลสำเร็จ (ข้อมูลว่าง ไม่ใส่ข้อมูลราชการจริง)');
}
function ensureTab_(ss,name,cols){
 let s=ss.getSheetByName(name);if(!s)s=ss.insertSheet(name);
 if(s.getLastRow()===0){s.getRange(1,1,1,cols.length).setValues([cols]).setFontWeight('bold').setBackground('#dce9f0');s.setFrozenRows(1);}
 else {const h=s.getRange(1,1,1,cols.length).getDisplayValues()[0];if(cols.some((v,i)=>h[i]!==v))throw new Error('หัวคอลัมน์ไม่ตรงในชีต '+name);}
 return s;
}
function normEmail_(x){return String(x||'').trim().toLowerCase()}
function yes_(x){return /^(true|1|yes|active)$/i.test(String(x||'').trim())}
function readRows_(s,cols){
 const last=s.getLastRow();if(last<2)return [];
 return s.getRange(2,1,last-1,cols.length).getDisplayValues().map((row,i)=>{const r={_row:i+2};cols.forEach((k,j)=>r[k]=row[j]);return r}).filter(r=>String(r[cols[0]]).trim()!=='');
}
// Text-formatted cells preserve ISO dates, leading zeros, and avoid formula injection.
function safeCell_(v){if(v===null||v===undefined)return '';const s=typeof v==='object'?JSON.stringify(v):String(v);return /^[=+\-@]/.test(s)?"'"+s:s;}
function writeRow_(s,cols,vals,row){const r=row||s.getLastRow()+1;s.getRange(r,1,1,cols.length).setNumberFormat('@').setValues([vals.map(safeCell_)]);return r}
function fail_(code,message){const e=new Error(message);e.code=code;throw e}
function out_(x){return ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON)}
function secureEq_(a,b){a=String(a||'');b=String(b||'');let d=a.length^b.length;for(let i=0;i<Math.max(a.length,b.length);i++)d|=(a.charCodeAt(i)||0)^(b.charCodeAt(i)||0);return d===0}
function doGet(){return out_({ok:false,error:'AUTH',message:'API นี้ต้องเรียกผ่านเว็บไซต์ที่ได้รับอนุญาต'})}
function doPost(e){
 const props=PropertiesService.getScriptProperties();
 let req;try{if(!e||!e.postData||e.postData.contents.length>150000)throw new Error();req=JSON.parse(e.postData.contents);if(!req||typeof req!=='object')throw new Error();}catch(_){return out_({ok:false,error:'INPUT',message:'คำขอไม่ถูกต้อง'})}
 const secret=props.getProperty('API_TOKEN');
 if(!secret||secret.length<32||!secureEq_(req.token,secret))return out_({ok:false,error:'AUTH',message:'API ไม่ได้รับอนุญาต'});
 const lock=LockService.getScriptLock();if(!lock.tryLock(12000))return out_({ok:false,error:'BUSY',message:'มีผู้ใช้กำลังบันทึก กรุณาลองใหม่'});
 try {
  const id=props.getProperty('SPREADSHEET_ID');if(!id)fail_('CONFIG','ยังไม่ได้ Run setupK9');
  const ss=SpreadsheetApp.openById(id), actor=authorize_(ss,req.actor);
  if(req.action==='upsert'||req.action==='remove')mutate_(ss,actor,req);
  else if(req.action==='master')masterMutate_(ss,actor,req);
  else if(req.action!=='read')fail_('INPUT','Action ไม่ถูกต้อง');
  SpreadsheetApp.flush();
  return out_({ok:true,user:actor,data:snapshot_(ss),master:masters_(ss)});
 }catch(err){return out_({ok:false,error:err.code||'SERVER',message:err.code?err.message:'เกิดข้อผิดพลาดใน Apps Script ให้ผู้ดูแลตรวจ Executions'})}
 finally{lock.releaseLock()}
}
function authorize_(ss,a){
 const email=normEmail_(a&&a.email),sub=String(a&&a.sub||'');
 if(!email||!sub||sub.length>255)fail_('AUTH','ไม่พบตัวตนผู้ใช้งาน');
 const s=ss.getSheetByName('Users'), list=readRows_(s,USERS), matches=list.filter(x=>normEmail_(x.email)===email&&yes_(x.active));
 if(matches.length!==1)fail_('AUTH','อีเมลนี้ไม่ได้รับอนุญาต หรือชื่อซ้ำใน Users');
 const u=matches[0],role=String(u.role).trim().toUpperCase();
 if(!['ADMIN','STAFF'].includes(role))fail_('AUTH','บทบาทไม่ถูกต้อง');
 if(u.googleSub&&u.googleSub!==sub)fail_('AUTH','บัญชี Google ไม่ตรงกับบัญชีที่ผูกไว้ กรุณาติดต่อผู้ดูแล');
 if(!u.googleSub){s.getRange(u._row,4).setNumberFormat('@').setValue(safeCell_(sub));}
 return {email:email,role:role};
}
function json_(v,defaultValue){try{return JSON.parse(v)}catch(_){return defaultValue}}
function decode_(r,k){
 const o={};DATA[k].cols.forEach(c=>{if(c!=='deleted')o[c]=r[c]});
 o.rev=Number(r.rev)||0;
 if('dogs' in o)o.dogs=json_(o.dogs,[]);
 if('originalPlan' in o)o.originalPlan=json_(o.originalPlan,null);
 if('weight' in o)o.weight=o.weight===''?null:Number(o.weight);
 if('amount' in o)o.amount=o.amount===''?null:Number(o.amount);
 return o;
}
function snapshot_(ss){const o={};Object.keys(DATA).forEach(k=>{const def=DATA[k];o[k]=readRows_(ss.getSheetByName(def.sheet),def.cols).filter(r=>!yes_(r.deleted)).map(r=>decode_(r,k))});return o}
function masters_(ss){const m={};Object.keys(MASTER).forEach(k=>m[k]=readRows_(ss.getSheetByName(MASTER[k]),['name','active','rev']).map(r=>({name:r.name,active:yes_(r.active),rev:Number(r.rev)||0})));return m}
function str_(x,label,max,required){const s=String(x??'').trim();if((required&&!s)||s.length>max)fail_('INPUT','ข้อมูล '+label+' ไม่ถูกต้อง');return s}
function date_(x){const s=str_(x,'วันที่',10,true);if(!/^\d{4}-\d{2}-\d{2}$/.test(s)||isNaN(new Date(s+'T00:00:00Z').getTime())||new Date(s+'T00:00:00Z').toISOString().slice(0,10)!==s)fail_('INPUT','วันที่ไม่ถูกต้อง');return s}
function num_(x,label,required){if(x===null||x===undefined||x===''){if(required)fail_('INPUT','กรุณาระบุ '+label);return null}const n=Number(x);if(!Number.isFinite(n)||n<0||n>1e12)fail_('INPUT',label+' ไม่ถูกต้อง');return n}
function dogs_(list,master,old){if(!Array.isArray(list)||!list.length||list.length>50)fail_('INPUT','กรุณาเลือกสุนัข');const dogs=[...new Set(list.map(x=>str_(x,'สุนัข',150,true)))];for(const x of dogs){if(!master.some(d=>d.name===x&&(d.active||(old||[]).includes(x))))fail_('INPUT','สุนัขไม่ได้เปิดใช้งาน: '+x)}return dogs}
function validate_(k,r,old,master){
 if(!r||typeof r!=='object')fail_('INPUT','ข้อมูลไม่ถูกต้อง');
 const a={date:date_(r.date),note:str_(r.note,'หมายเหตุ',3000,false)};
 if(k!=='live')a.dogs=dogs_(r.dogs,k==='care'?master.dogs.map(d=>({...d,active:true})):master.dogs,old?.dogs);
 if(k==='ops'){
  a.time=str_(r.time,'เวลา',5,false);if(a.time&&!/^([01]\d|2[0-3]):[0-5]\d$/.test(a.time))fail_('INPUT','เวลาไม่ถูกต้อง');
  a.site=str_(r.site,'สถานที่',150,true);if(!master.sites.some(x=>x.name===a.site&&(x.active||old?.site===a.site)))fail_('INPUT','สถานที่ไม่ได้เปิดใช้งาน');
  a.status=String(r.status||'planned');if(!['planned','done','cancelled'].includes(a.status))fail_('INPUT','สถานะไม่ถูกต้อง');
  const today=Utilities.formatDate(new Date(),'Asia/Bangkok','yyyy-MM-dd');if(a.status==='done'&&a.date>today)fail_('INPUT','ไม่สามารถยืนยันผลในอนาคต');
  a.originalPlan=old?.originalPlan||{date:old?.date||a.date,time:old?.time||a.time,site:old?.site||a.site,dogs:old?.dogs||a.dogs};
  a.confirmedAt=a.status==='done'?(old?.confirmedAt||new Date().toISOString()):'';
 }
 if(k==='training'||k==='live'){a.odor=str_(r.odor,'ประเภทกลิ่น',150,true);a.result=str_(r.result,'ผล',200,true)}
 if(k==='live'){a.weight=num_(r.weight,'น้ำหนัก',true);a.amount=num_(r.amount,'มูลค่า',false)}
 if(k==='health'){a.exam=str_(r.exam,'รายการตรวจ',500,true);a.result=str_(r.result,'ผลตรวจ',200,true)}
 if(k==='care'){a.end=date_(r.end);if(a.end<a.date)fail_('INPUT','วันสิ้นสุดก่อนวันเริ่มต้น');a.care=str_(r.care,'ประเภทดูแล',150,true)}
 return a;
}
function mutate_(ss,actor,req){
 const k=req.kind;if(!Object.prototype.hasOwnProperty.call(DATA,k))fail_('INPUT','หมวดไม่ถูกต้อง');
 const def=DATA[k],s=ss.getSheetByName(def.sheet),id=str_(req.id||req.record?.id,'รหัสรายการ',100,true);
 if(!/^[A-Za-z0-9_-]+$/.test(id))fail_('INPUT','รหัสไม่ถูกต้อง');
 const raw=readRows_(s,def.cols).find(r=>r.id===id),existing=raw&&!yes_(raw.deleted)?decode_(raw,k):null;
 const expected=Number(req.expectedRev);
 if(raw&&yes_(raw.deleted))fail_('CONFLICT','รายการถูกลบโดยผู้ใช้อื่น กรุณาโหลดข้อมูลใหม่');
 if((existing&&existing.rev!==expected)||(!existing&&expected!==0))fail_('CONFLICT','มีเจ้าหน้าที่คนอื่นแก้ไขรายการนี้แล้ว กรุณาโหลดข้อมูลใหม่และตรวจสอบก่อนบันทึก');
 if(req.action==='remove'&&!existing)fail_('NOT_FOUND','ไม่พบรายการ');
 const rev=(existing?.rev||0)+1,deleted=req.action==='remove';
 const a=deleted?existing:validate_(k,req.record,existing,masters_(ss));a.id=id;a.rev=rev;a.deleted=deleted?'TRUE':'FALSE';a.updatedAt=new Date().toISOString();a.updatedBy=actor.email;
 writeRow_(s,def.cols,def.cols.map(c=>a[c]),raw?raw._row:undefined);
 audit_(ss,actor,deleted?'DELETE':existing?'UPDATE':'CREATE',k,id,rev,existing,a);
}
function masterMutate_(ss,actor,req){
 if(actor.role!=='ADMIN')fail_('AUTH','เฉพาะผู้ดูแลระบบแก้ไขทะเบียนได้');
 const k=req.kind;if(!Object.prototype.hasOwnProperty.call(MASTER,k))fail_('INPUT','ทะเบียนไม่ถูกต้อง');
 const item=req.item||{},name=str_(item.name,'ชื่อ',150,true);
 const cols=['name','active','rev'],s=ss.getSheetByName(MASTER[k]),old=readRows_(s,cols).find(r=>r.name===name);
 const rev=old?Number(old.rev)||0:0;
 if(rev!==Number(req.expectedRev))fail_('CONFLICT','ทะเบียนถูกแก้ไขโดยผู้อื่น กรุณาโหลดใหม่');
 const active=item.active===true;
 const a={name:name,active:active,rev:rev+1};
 writeRow_(s,cols,[name,active?'TRUE':'FALSE',a.rev],old?old._row:undefined);
 audit_(ss,actor,old?'MASTER_UPDATE':'MASTER_CREATE',k,name,a.rev,old,a);
}
function audit_(ss,actor,action,kind,id,rev,before,after){writeRow_(ss.getSheetByName('Audit'),AUDIT,[new Date().toISOString(),actor.email,action,kind,id,rev,before||'',after||''])}
