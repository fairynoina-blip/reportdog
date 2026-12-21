const fs=require('fs'),vm=require('vm'),assert=require('assert'),path=require('path');
const base=path.join(__dirname,'..');
class Range{constructor(s,r,c,n=1,m=1){Object.assign(this,{s,r,c,n,m})}setNumberFormat(){return this}setFontWeight(){return this}setBackground(){return this}setValues(v){v.forEach((rr,i)=>rr.forEach((x,j)=>{this.s.a[this.r+i-1]??=[];this.s.a[this.r+i-1][this.c+j-1]=String(x).replace(/^'(?=[=+\-@])/,'')}));return this}setValue(x){return this.setValues([[x]])}getDisplayValues(){return Array.from({length:this.n},(_,i)=>Array.from({length:this.m},(_,j)=>this.s.a[this.r+i-1]?.[this.c+j-1]||''))}}
class Sheet{constructor(){this.a=[]}getLastRow(){return this.a.length}getRange(r,c,n,m){return new Range(this,r,c,n,m)}setFrozenRows(){}}
const ss={s:{},getSheetByName(n){return this.s[n]||null},insertSheet(n){return this.s[n]=new Sheet()},getId(){return 'test-id'},setSpreadsheetTimeZone(){}};
const props={API_TOKEN:'test-only-secret-not-real-1234567890',ADMIN_EMAIL:'admin@example.com'},p={getProperty:k=>props[k],setProperty:(k,v)=>props[k]=v};
const ctx={console,PropertiesService:{getScriptProperties:()=>p},SpreadsheetApp:{getActiveSpreadsheet:()=>ss,openById:()=>ss,flush(){}},Logger:{log(){}},LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},Utilities:{formatDate:()=> '2026-12-19',getUuid:()=> '12345678-1234-1234-1234-123456789012'},ContentService:{createTextOutput:x=>({value:x,setMimeType(){return this}}),MimeType:{JSON:'json'}}};
vm.createContext(ctx);vm.runInContext(fs.readFileSync(path.join(base,'google-apps-script/Code.gs'),'utf8'),ctx);
vm.runInContext('setupK9()',ctx);assert(Object.keys(ss.s).length===9);
const actor={email:'admin@example.com',sub:'sub1'};
function call(body,a=actor,token=props.API_TOKEN){ctx.req={postData:{contents:JSON.stringify({...body,actor:a,token})}};return JSON.parse(vm.runInContext('doPost(req).value',ctx))}
assert.equal(call({action:'read'},actor,'wrong').ok,false);
assert.equal(call({action:'read'},{email:'outsider@example.com',sub:'other'}).ok,false);
assert.equal(call({action:'read'}).ok,true);
assert.equal(ss.s.Users.a[1][3],'sub1');
ss.s.Users.a.push(['staff@example.com','STAFF','TRUE','']);
const staff={email:'staff@example.com',sub:'sub2'};
assert.equal(call({action:'master',kind:'dogs',item:{name:'Demo Dog',active:true},expectedRev:0},staff).ok,false);
assert.equal(call({action:'master',kind:'dogs',item:{name:'Demo Dog',active:true},expectedRev:0}).ok,true);
assert.equal(call({action:'master',kind:'sites',item:{name:'Demo Site',active:true},expectedRev:0}).ok,true);
const rec={id:'ops-1',date:'2026-12-01',time:'09:00',site:'Demo Site',dogs:['Demo Dog'],status:'planned',note:'=formula-not-executed'};
let r=call({action:'upsert',kind:'ops',id:rec.id,record:rec,expectedRev:0},staff);
assert(r.ok);assert.equal(r.data.ops[0].rev,1);assert.equal(r.data.ops[0].status,'planned');
r=call({action:'upsert',kind:'ops',id:rec.id,record:{...rec,status:'done'},expectedRev:1});assert(r.ok);assert.equal(r.data.ops[0].status,'done');assert.equal(r.data.ops[0].rev,2);
assert.equal(call({action:'upsert',kind:'ops',id:rec.id,record:{...rec,status:'cancelled'},expectedRev:1},staff).error,'CONFLICT');
assert.equal(call({action:'upsert',kind:'ops',id:'ops-2',record:{...rec,date:'2027-01-01',status:'done'},expectedRev:0},staff).error,'INPUT');
assert.equal(call({action:'remove',kind:'ops',id:rec.id,expectedRev:2},staff).data.ops.length,0);
assert(ss.s.Audit.getLastRow()>4);
ss.s.Users.a[2][2]='FALSE';assert.equal(call({action:'read'},staff).error,'AUTH');
console.log('PASS Apps Script: setup, allowlist and binding, roles, records, revisions, future date, soft delete, audit, revoked staff');
const html=fs.readFileSync(path.join(base,'public/index.html'),'utf8');
const code=html.match(/<script>([\s\S]+)<\/script>/)[1];assert(!html.includes('ฮาร์วี่'));assert(!html.includes('localStorage'));assert(!html.includes(props.API_TOKEN));
const els={};function el(id){return els[id]??=( {value:['#month','#entryMonth','#scheduleMonth'].includes(id)?'2026-11':id==='#scheduleFilter'?'all':id==='#reportMode'?'month':id==='#yearBasis'?'calendar':id==='#reportYear'?'2569':id==='#reportQuarter'?'1':'',checked:true,innerHTML:'',textContent:'',classList:{toggle(){},add(){},remove(){}},querySelectorAll(){return []},scrollIntoView(){},showModal(){this.open=true},close(){this.open=false},reportValidity(){return true}})}
const browser={console,document:{querySelector:el,querySelectorAll:()=>[],body:{classList:{add(){},remove(){}}}},window:{scrollTo(){}},fetch:async()=>({ok:false,json:async()=>({message:'test only'})}),setInterval(){},alert(){},confirm:()=>true,crypto:require('crypto').webcrypto};
vm.createContext(browser);vm.runInContext(code,browser);const run=s=>vm.runInContext(s,browser);
run("db.ops=[{id:'a',date:'2026-10-01',site:'Demo',dogs:['A'],status:'done'},{id:'b',date:'2026-12-01',site:'Demo',dogs:['A'],status:'planned'},{id:'c',date:'2027-01-01',site:'Demo',dogs:['A'],status:'done'}];db.care=[{id:'d',date:'2026-09-30',end:'2026-10-02',dogs:['A'],care:'Demo'}]");
el('#reportMode').value='quarter';el('#yearBasis').value='fiscal';el('#reportYear').value='2570';el('#reportQuarter').value='1';
assert.equal(run('reportRange().start'),'2026-10-01');assert.equal(run('reportRange().end'),'2027-01-01');assert.equal(run("periodRows('ops',reportRange()).length"),1);assert.equal(run("periodRows('ops',reportRange(),true).length"),2);assert.equal(run("periodRows('care',reportRange()).length"),1);run('renderReport()');assert(els['#reportBody'].innerHTML.includes('ไตรมาส 1'));assert(els['#reportBody'].innerHTML.includes('3. ผลการดูแลสุขภาพ'));
el('#reportMode').value='year';assert.equal(run('reportRange().months.length'),12);assert.equal(run("periodRows('ops',reportRange()).length"),2);
el('#yearBasis').value='calendar';assert.equal(run('reportRange().start'),'2027-01-01');assert.equal(run('reportRange().end'),'2028-01-01');
el('#reportMode').value='month';el('#month').value='2026-12';assert.equal(run("periodRows('ops',reportRange()).length"),0);
run('renderReport()');run('reviewed=[true,true,true]');run('renderReport()');assert(run('reviewed.every(Boolean)'));run("db.ops[1].rev=2;renderReport()");assert(!run('reviewed.some(Boolean)'));
// All five official-style tables must preserve full record contents and every dog.
const mockOps=[{id:'t1',date:'2026-11-02',time:'09:00',site:'จุดตัวอย่าง',dogs:['สุนัข A','สุนัข B','สุนัข C'],note:'ทดสอบ <ข้อความ>',status:'done'},
{id:'t2',date:'2026-11-02',site:'จุดสอง',dogs:['สุนัข D'],note:'',status:'done'},
{id:'t3',date:'2026-11-03',site:'จุดสาม',dogs:['สุนัข E'],note:'',status:'done'}];
browser.mockOps=mockOps;
const dhtml=run("detail('ops',mockOps,'ตาราง')");
assert(dhtml.includes('colspan="2"'));assert(dhtml.includes('2 พฤศจิกายน 2569'));assert(dhtml.includes('09:00'));assert(dhtml.includes('สุนัข B\nสุนัข C'));assert(dhtml.includes('&lt;ข้อความ&gt;'));assert.equal((dhtml.match(/class="detail-no">1<\/td>/g)||[]).length,2);assert(dhtml.includes('class="detail-no">2</td>'));
assert(run("detail('training',[{date:'2026-11-05',odor:'กลิ่นทดสอบ',dogs:['A','B','C'],result:'ผ่าน',note:'หมายเหตุทดสอบ'}],'ตาราง')").includes('หมายเหตุทดสอบ'));
assert(run("detail('health',[{date:'2026-11-05',dogs:['A','B','C'],exam:'ตรวจสุขภาพ',result:'ปกติ',note:'รายละเอียด'}],'ตาราง')").includes('สุนัข 3 ตัว'));
assert(run("detail('care',[{date:'2026-11-01',end:'2026-11-30',dogs:['A'],care:'อาหารเสริม',note:'รายละเอียด'}],'ตาราง')").includes('30 พฤศจิกายน 2569'));
assert(run("detail('live',[{date:'2026-11-02',odor:'กลิ่นตัวอย่าง',weight:0,amount:null,result:'ตอบสนอง',note:'บันทึกตัวอย่าง'}],'ตาราง')").includes('ไม่ระบุ'));
assert(run("detail('ops',[],'ตาราง')").includes('colspan="6"'));
assert.equal((run("detail('ops',Array.from({length:90},(_,i)=>({date:'2026-11-02',site:'ตัวอย่าง '+i,dogs:['A','B']})),'ตาราง')").match(/class="detail-no"/g)||[]).length,90);
console.log('PASS print detail tables: official columns, group ordinals, 3+ dogs, escaped notes, date range, 90 rows retained');
console.log('PASS frontend: review preserved if unchanged and reset when revision changes');
console.log('PASS frontend: no embedded source data, fiscal Q1/year boundaries, calendar year, month, planned exclusion, care overlap, 3 report sections');
(async()=>{
 const apiCode=fs.readFileSync(path.join(base,'netlify/functions/api.js'),'utf8');let sent;
 const apictx={exports:{},require:n=>({OAuth2Client:class{async verifyIdToken(o){if(o.idToken!=='valid')throw Error('invalid');assert.equal(o.audience,'client-test');return {getPayload:()=>({email_verified:true,email:'verified@example.com',sub:'valid-sub'})}}}}),process:{env:{GOOGLE_CLIENT_ID:'client-test',GAS_WEB_APP_URL:'https://script.google.com/macros/s/example/exec',GAS_API_TOKEN:'fake-not-real-12345678901234567890'}},AbortSignal,fetch:async(url,opts)=>{sent=JSON.parse(opts.body);return {text:async()=>JSON.stringify({ok:true,user:{email:'verified@example.com'},data:{},master:{}})}}};
 vm.createContext(apictx);vm.runInContext(apiCode,apictx);
 const h=apictx.exports.handler,evt={httpMethod:'POST',headers:{authorization:'Bearer valid'},body:JSON.stringify({action:'read',actor:{email:'spoof@example.com'}})};
 assert.equal((await h({...evt,headers:{}})).statusCode,401);
 assert.equal((await h({...evt,headers:{authorization:'Bearer invalid'}})).statusCode,401);
 assert.equal((await h(evt)).statusCode,200);assert.equal(sent.actor.email,'verified@example.com');
 const get=await h({httpMethod:'GET'});assert(!get.body.includes('fake-not-real'));assert(get.body.includes('client-test'));
 console.log('PASS Netlify proxy: auth required, invalid token rejected, client spoof ignored, config exposes only client ID');
})().catch(e=>{console.error(e);process.exitCode=1});
