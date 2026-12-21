'use strict';
const { OAuth2Client } = require('google-auth-library');
const oauth = new OAuth2Client();
const reply=(statusCode,body)=>({statusCode,headers:{'content-type':'application/json; charset=utf-8','cache-control':'no-store','x-content-type-options':'nosniff'},body:JSON.stringify(body)});
const actions=new Set(['read','upsert','remove','master']);
exports.handler=async(event)=>{
 const method=event.httpMethod;
 const clientId=process.env.GOOGLE_CLIENT_ID;
 if(method==='GET') {
  if(!clientId)return reply(503,{ok:false,error:'CONFIG',message:'ยังไม่ได้ตั้ง GOOGLE_CLIENT_ID ใน Netlify'});
  return reply(200,{ok:true,clientId});
 }
 if(method!=='POST')return reply(405,{ok:false,error:'METHOD',message:'Method not allowed'});
 const url=process.env.GAS_WEB_APP_URL,secret=process.env.GAS_API_TOKEN;
 if(!clientId||!url||!secret||secret.length<32||!/^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(url))return reply(503,{ok:false,error:'CONFIG',message:'ตรวจสอบ GOOGLE_CLIENT_ID, GAS_WEB_APP_URL และ GAS_API_TOKEN'});
 let data,payload;
 try{
  if(!event.body||event.body.length>100000)throw new Error('body');
  data=JSON.parse(event.body);
  if(!data||!actions.has(data.action))throw new Error('action');
 }catch{return reply(400,{ok:false,error:'INPUT',message:'คำขอไม่ถูกต้อง'});}
 const header=event.headers?.authorization||event.headers?.Authorization||'';
 if(!header.startsWith('Bearer '))return reply(401,{ok:false,error:'AUTH',message:'กรุณาเข้าสู่ระบบด้วย Google'});
 try{
  const ticket=await oauth.verifyIdToken({idToken:header.slice(7),audience:clientId});
  payload=ticket.getPayload();
  if(!payload||payload.email_verified!==true||!payload.email||!payload.sub)throw new Error('identity');
 }catch{return reply(401,{ok:false,error:'AUTH',message:'การเข้าสู่ระบบหมดอายุหรือไม่ถูกต้อง กรุณาเข้าสู่ระบบใหม่'});}
 try{
  // Identity comes only from a verified Google token, never a client-supplied email.
  const res=await fetch(url,{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify({token:secret,actor:{email:payload.email.toLowerCase(),sub:payload.sub},action:data.action,kind:data.kind,record:data.record,id:data.id,expectedRev:data.expectedRev,item:data.item}),redirect:'follow',signal:AbortSignal.timeout(25000)});
  const raw=await res.text();let out;try{out=JSON.parse(raw)}catch{return reply(502,{ok:false,error:'GAS',message:'Apps Script ไม่ได้ตอบ JSON ตรวจ URL /exec และสิทธิ์การ Deploy'});}
  if(!out||typeof out.ok!=='boolean')return reply(502,{ok:false,error:'GAS',message:'คำตอบ Apps Script ไม่ถูกต้อง'});
  if(!out.ok){const map={AUTH:403,INPUT:400,CONFLICT:409,NOT_FOUND:409,BUSY:503,CONFIG:502};return reply(map[out.error]||502,{ok:false,error:out.error,message:out.message||'ทำรายการไม่สำเร็จ'});}
  return reply(200,out);
 }catch{return reply(502,{ok:false,error:'GAS',message:'เชื่อมต่อ Google Sheets ไม่สำเร็จ โปรดลองอีกครั้งและตรวจสอบก่อนบันทึกซ้ำ'});}
};
