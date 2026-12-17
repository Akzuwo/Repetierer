import {isLegacyEmail,isSluzEmail} from './sluz.js';
export const DAILY_LIMIT=200;
export function mailConfigured(env){return typeof env.BREVO_API_KEY==='string' && env.BREVO_API_KEY.trim().length>0;}
export function mailDay(now=new Date()){return now.toISOString().slice(0,10);}
const fail=(status,publicCode)=>{throw Object.assign(new Error(publicCode),{status,publicCode});};
export async function mailStatus(env){
  const row=await env.DB.prepare('SELECT used FROM mail_daily WHERE day = ?').bind(mailDay()).first();
  return {supported:true,configured:mailConfigured(env),dailyLimit:DAILY_LIMIT,used:row?.used||0,remaining:DAILY_LIMIT-(row?.used||0),resetTimezone:'UTC',scope:'shared'};
}
export async function sendMail(env,owner,data,fetcher=fetch){
  if(!mailConfigured(env))fail(503,'mail_not_configured');
  if(!/^[a-f0-9-]{36}$/.test(data.idempotencyKey||''))fail(400,'invalid_mail');
  const message=data.message;
  const validRecipient = data.emailPolicy === undefined ? isLegacyEmail : isSluzEmail;
  if(!message || !validRecipient(message.to))fail(400,'invalid_mail');
  if(typeof message.subject!=='string'||!message.subject.trim()||message.subject.length>250||/[\r\n]/.test(message.subject))fail(400,'invalid_mail');
  for(const key of ['text','html'])if(message[key]!==undefined && (typeof message[key]!=='string'||message[key].length>200000))fail(400,'invalid_mail');
  if(!message.text && !message.html)fail(400,'invalid_mail');
  const attachments=message.attachments||[];
  if(!Array.isArray(attachments)||attachments.length>1)fail(400,'invalid_mail');
  const attachment=attachments.map(a=>{
    if(!a||typeof a.filename!=='string'||! /^[^\r\n/\\]{1,150}\.pdf$/i.test(a.filename)||typeof a.content!=='string'||a.content.length>7000000||! /^[A-Za-z0-9+/]+={0,2}$/.test(a.content)||!a.content.startsWith('JVBER'))fail(400,'invalid_mail');
    return {name:a.filename,content:a.content};
  });
  // Never accept recipient lists, arbitrary senders, URLs, files, CC/BCC or provider options.
  const payload={sender:{email:'no-reply@akzuwo.ch',name:'Philosophie Mündlich beurteilung'},to:[{email:message.to}],subject:message.subject,...(message.text?{textContent:message.text}:{}),...(message.html?{htmlContent:message.html}:{}),...(attachment.length?{attachment}: {}),...(env.MAIL_SANDBOX==='true'?{headers:{'X-Sib-Sandbox':'drop'}}:{})};
  const digest=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',new TextEncoder().encode(JSON.stringify(payload)))),v=>v.toString(16).padStart(2,'0')).join('');
  const id=owner+':'+data.idempotencyKey,day=mailDay();
  const results=await env.DB.batch([
    env.DB.prepare('INSERT OR IGNORE INTO mail_daily(day,used) VALUES (?,0)').bind(day),
    env.DB.prepare("INSERT OR IGNORE INTO mail_jobs(id,teacher_id,payload_hash,day,status,created_at) SELECT ?,?,?,?,'sending',? WHERE (SELECT used FROM mail_daily WHERE day=?) < 200").bind(id,owner,digest,day,Date.now(),day)
  ]);
  if(!results[1].meta.changes){
    const job=await env.DB.prepare('SELECT * FROM mail_jobs WHERE id=?').bind(id).first();
    if(!job)fail(429,'mail_daily_limit');
    if(job.payload_hash!==digest)fail(409,'mail_key_conflict');
    if(job.status==='sent')return {sent:true,messageId:job.message_id,replayed:true};
    fail(409,job.status==='failed'?'mail_failed':'mail_delivery_uncertain');
  }
  let response;
  try {
    response=await fetcher('https://api.brevo.com/v3/smtp/email',{method:'POST',headers:{'api-key':env.BREVO_API_KEY,'Content-Type':'application/json',Accept:'application/json'},body:JSON.stringify(payload),signal:AbortSignal.timeout(20000),redirect:'manual'});
  }catch(error){
    console.error(JSON.stringify({event:'mail_transport_error',name:error.name}));
    await env.DB.prepare("UPDATE mail_jobs SET status='unknown' WHERE id=?").bind(id).run();
    throw Object.assign(new Error('mail_delivery_uncertain'),{status:502,publicCode:'mail_delivery_uncertain',mailDiagnostic:{phase:'transport',name:error.name}});
  }
  if(!response.ok){
    console.error(JSON.stringify({event:'mail_provider_error',status:response.status}));
    await env.DB.prepare("UPDATE mail_jobs SET status=? WHERE id=?").bind(response.status>=500?'unknown':'failed',id).run();
    throw Object.assign(new Error('mail_provider_error'),{status:502,publicCode:response.status>=500?'mail_delivery_uncertain':'mail_provider_rejected',mailDiagnostic:{phase:'provider',status:response.status}});
  }
  let result;try{result=await response.json();}catch{}
  if(typeof result?.messageId!=='string'){
    await env.DB.prepare("UPDATE mail_jobs SET status='unknown' WHERE id=?").bind(id).run();fail(502,'mail_delivery_uncertain');
  }
  await env.DB.prepare("UPDATE mail_jobs SET status='sent',message_id=? WHERE id=?").bind(result.messageId,id).run();
  return {sent:true,messageId:result.messageId};
}
