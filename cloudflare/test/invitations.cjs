const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { spawn, spawnSync } = require('node:child_process');
const root = path.join(__dirname,'../..');
const wrangler = path.join(root,'node_modules/wrangler/bin/wrangler.js');
const BASE = '/app/services/repetierer/';

test('Worker und lokales D1 schützen persönliche Einladungen und SLUZ-Adressen', {timeout:120000}, async t => {
  fs.mkdirSync(path.join(root,'.cloudflare-test'),{recursive:true});
  const directory = fs.mkdtempSync(path.join(root,'.cloudflare-test','e2e-'));
  const env = {...process.env, NODE_USE_SYSTEM_CA:'1', WRANGLER_SEND_METRICS:'false'};
  const token = 'rt_' + crypto.randomBytes(32).toString('base64url');
  const otherToken = 'rt_' + crypto.randomBytes(32).toString('base64url');
  const hash = x => crypto.createHash('sha256').update(x).digest('hex');
  const seed = path.join(directory,'seed.sql');
  const expiry = Date.now()+86400000;
  fs.writeFileSync(seed, `INSERT INTO teachers VALUES ('teacher-a','${hash(token)}','Test A',${expiry},NULL); INSERT INTO teachers VALUES ('teacher-b','${hash(otherToken)}','Test B',${expiry},NULL);`);
  const run = (...args) => {
    const result=spawnSync(process.execPath,[wrangler,...args,'--config','cloudflare/wrangler.example.jsonc','--persist-to',directory],{cwd:root,env,encoding:'utf8',windowsHide:true});
    assert.equal(result.status,0, result.stderr);
  };
  run('d1','migrations','apply','repetierer-assessment','--local');
  run('d1','execute','repetierer-assessment','--local','--file',seed);
  fs.unlinkSync(seed);
  const net = require('node:net');
  const port=await new Promise(resolve=>{const server=net.createServer();server.listen(0,'127.0.0.1',()=>{const p=server.address().port;server.close(()=>resolve(p));});});
  const server=spawn(process.execPath,[wrangler,'dev','--config','cloudflare/wrangler.example.jsonc','--local','--port',String(port),'--persist-to',directory,'--test-scheduled'],{cwd:root,env,windowsHide:true,stdio:['ignore','pipe','pipe']});
  let output=''; server.stdout.on('data',c=>output+=c);server.stderr.on('data',c=>output+=c);
  t.after(async()=>{server.kill(); await Promise.race([new Promise(resolve=>server.once('exit',resolve)),new Promise(resolve=>setTimeout(resolve,3000))]);});
  const origin='http://127.0.0.1:'+port;
  let ready=false;
  for(let i=0;i<150;i++) {try {if((await fetch(origin+BASE+'api/health')).ok){ready=true;break;}}catch{} await new Promise(r=>setTimeout(r,100));}
  assert.ok(ready, "Lokaler Worker nicht bereit");
  const id = crypto.randomUUID();
  const teacherPath = 'teacher/rounds/' + id;
  const request = (resource,method='GET',data,bearer,invite) => fetch(origin+BASE+'api/'+resource, {
    method, headers:{'Content-Type':'application/json', ...(bearer ? {Authorization:'Bearer '+bearer} : {}),
      ...(invite ? {'X-Repetierer-Invitation':invite} : {})},body:JSON.stringify(data)
  });
  const criteria = [{id:'a',label:'Test',scaleLabels:['1','2','3','4','5']}];
  assert.equal((await request(teacherPath,'PUT',{title:'Test',criteria,maxResponses:3},token)).status,201);
  const generate = () => crypto.randomBytes(32).toString('base64url');
  const [first,second] = [generate(),generate()];
  const register = (codes,bearer=token) => request(teacherPath+'/invitations','PUT',{hashes:codes.map(hash)},bearer);
  assert.equal((await register([first],otherToken)).status,404);
  assert.equal((await register([first,first])).status,400);
  for (let i=0;i<2;i++) assert.equal((await (await register([first,second])).json()).registered,2);
  assert.equal((await register([generate(),generate()])).status,409);
  const personal = (code,data) => request('public/invitation'+(data?'/responses':''),data?'POST':'GET',data,null,code);
  assert.equal((await personal(generate())).status,404);
  const meta = await (await personal(first)).json();
  assert.equal(meta.round.title,'Test');
  assert.equal(meta.round.id,undefined);
  const payload = {answers:{a:4},browserToken:generate(),name:'Fremder Name',email:'anna@sluz.ch'};
  for (const email of ['anna@example.org','anna@sluz.ch.example.org','anna@@sluz.ch','a..b@sluz.ch']) {
    assert.equal((await personal(first,{...payload,email})).status,400);
    assert.equal((await request('public/rounds/'+id+'/responses','POST',{...payload,email})).status,400);
  }
  const posted = await Promise.all([personal(first,payload),personal(first,{...payload,browserToken:generate()})]);
  assert.deepEqual(posted.map(r=>r.status).sort(),[201,409]);
  assert.equal((await personal(first,{...payload,email:'c@sluz.ch',browserToken:generate()})).status,409);
  assert.equal((await personal(second,{...payload,browserToken:generate()})).status,409);
  assert.equal((await personal(second,{...payload,email:'b@SLUZ.CH',browserToken:generate()})).status,201);
  const {responses} = await (await request(teacherPath+'/responses','GET',undefined,token)).json();
  assert.deepEqual(responses.map(r=>r.invitationHash),[hash(first),hash(second)]);
  assert.ok(responses.every(r=>r.name !== payload.name));
  assert.equal(responses[1].email,'b@sluz.ch');
  assert.equal((await request(teacherPath+'/close','POST',{},token)).status,200);
  assert.equal((await personal(second,payload)).status,410);
  assert.equal((await register([first])).status,410);
  assert.equal((await request(teacherPath,'DELETE',undefined,token)).status,200);
  assert.equal((await personal(first)).status,404);
});
