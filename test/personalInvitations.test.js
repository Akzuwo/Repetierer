const test = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const { AssessmentStore } = require('../src/assessment/assessmentStore');
const { personalInvitations, deliverInvitations } = require('../src/assessment/personalInvitations');
const { publicRound, setManualEmail } = require('../src/assessment/studentContact');
const { isSluzEmail } = require('../src/assessment/matching');
const { validateResponse } = require('../src/assessment/assessmentApiClient');

function setup() {
	const dir = fs.mkdtempSync(path.join(os.tmpdir(),'repetierer-invitations-'));
	const students = [{name:'Anna Beispiel',id:0},{name:'Anna Beispiel',id:1}];
	const context = [path.join(dir,'test.xlsx'),'A',students];
	const data = path.join(dir,'data.json');
	const store = new AssessmentStore(data);
	const id = store.createRound(...context,{title:'Test'}).id;
	const {classRecord,round} = store.getRound(...context,id);
	round.cloudStatus='open';
	const config = {teacherToken:crypto.randomBytes(32).toString('hex')};
	const formUrl='https://school.invalid/app/services/repetierer/';
	const batch = () => personalInvitations({classRecord,round,config,formUrl});
	return {context, data, store, classRecord, round, config, batch};
}

test('Personal codes are stable, per round, confidential and unambiguous after restart',()=>{
	const {context,data,store,classRecord,round,config,batch}=setup();
	const {mapping,document,view}=batch();
	assert.equal(view.canSend,false);
	assert.deepEqual(batch().document,document);
	assert.equal(new Set(document.recipients.map(r=>r.link)).size,2);
	for(const [i,row] of document.recipients.entries()){
		const url=new URL(row.link);
		assert.equal(url.search,'');
		assert.deepEqual(Object.keys(row),['name','link']);
		const token=new URLSearchParams(url.hash.slice(1)).get('invite');
		assert.match(token,/^[a-zA-Z0-9_-]{43}$/);
		assert.equal(mapping[crypto.createHash('sha256').update(token).digest('hex')],classRecord.students[i].id);
	}
	assert.ok(!JSON.stringify(document).includes(config.teacherToken));
	round.invitationStudents=mapping;
	store.save();
	const disk=fs.readFileSync(data,'utf8');
	assert.ok(!disk.includes(document.recipients[0].link.split('=')[1]));
	assert.ok(!disk.includes(config.teacherToken));
	const restarted=new AssessmentStore(data);
	const answers=Object.fromEntries(round.criteria.map(c=>[c.id,5]));
	const incoming={responseId:'test',timestamp:new Date().toISOString(),roundId:round.externalRoundId,
		name:'Falscher Name',email:'anna@sluz.ch',answers,invitationHash:Object.keys(mapping)[1]};
	const response=validateResponse(incoming,round.externalRoundId,round.criteria);
	restarted.applyResponses(...context,round.id,[response]);
	const result=restarted.getRound(...context,round.id);
	const [first,second]=result.classRecord.students;
	assert.equal(first.email,'');
	assert.equal(second.email,'anna@sluz.ch');
	assert.equal(result.round.assessments[second.id].matchMethod,'invitation');
	assert.equal(publicRound(result.round,result.classRecord.students).invitationStudents,undefined);
	assert.throws(()=>validateResponse({...incoming,invitationHash:'invalid'},round.externalRoundId,round.criteria));
	assert.throws(()=>validateResponse({...incoming,email:'anna@example.invalid'},round.externalRoundId,round.criteria));
	restarted.applyResponses(...context,round.id,[{...response,externalResponseId:'unknown',invitationHash:'b'.repeat(64)}]);
	assert.equal(result.round.unmatchedResponses.length,1);
	round.externalRoundId=crypto.randomUUID();
	assert.notEqual(batch().document.recipients[0].link,document.recipients[0].link);
	round.cloudStatus='closed';
	assert.throws(batch,/offenen/);
});

test('Eine ältere Klassenantwort bleibt lesbar und ersetzt keine aktuelle SLUZ-Adresse',()=>{
	const {store,context,classRecord,round,batch}=setup();
	const [student]=classRecord.students;
	setManualEmail(student,'aktuell@sluz.ch');
	const incoming={responseId:'alt',timestamp:new Date().toISOString(),roundId:round.externalRoundId,
		name:student.name,email:'alt@example.org',answers:Object.fromEntries(round.criteria.map(c=>[c.id,3]))};
	const response=validateResponse(incoming,round.externalRoundId,round.criteria);
	store.applyResponses(...context,round.id,[response]);
	assert.equal(round.externalResponses.length,1);
	assert.equal(student.email,'aktuell@sluz.ch');
	assert.equal(batch().view.rows[0].email,'aktuell@sluz.ch');
	assert.throws(()=>validateResponse({...incoming,invitationHash:'a'.repeat(64)},round.externalRoundId,round.criteria));
});

test('Student addresses must be unique SLUZ addresses. The export never contains them',async()=>{
	const {classRecord,round,batch}=setup();
	const [first,second]=classRecord.students;
	for (const invalid of ['anna@sluz.ch.test','x@example.org','x@sub.sluz.ch','a..b@sluz.ch','x@sluz.ch\ny@sluz.ch','x.@sluz.ch','@sluz.ch']) {
		assert.equal(isSluzEmail(invalid),false);
		assert.throws(()=>setManualEmail(first,invalid));
	}
	setManualEmail(first,'Anna_Beispiel@SLUZ.CH');
	assert.equal(batch().view.canSend,false);
	setManualEmail(second,'anna_beispiel@sluz.ch');
	assert.equal(batch().view.canSend,false);
	await assert.rejects(deliverInvitations({batch:batch(),round}),/eindeutige/);
	setManualEmail(second,'anna2@sluz.ch');
	assert.equal(batch().view.canSend,true);
	assert.equal(JSON.stringify(batch().document).includes('@'),false);
});

test('Direct delivery is one-to-one, checks the roster and skips already sent and uncertain messages',async()=>{
	const {classRecord,round,batch,store}=setup();
	const [a,b]=classRecord.students;
	setManualEmail(a,'a+test@sluz.ch');setManualEmail(b,'b@sluz.ch');
	const log=[];
	const send=async message=>{
		log.push(message);
		if(message.to===b.email)throw Object.assign(new Error(),{code:log.length===2?'MAIL_PROVIDER_REJECTED':'ETIMEDOUT'});
	};
	const run=(stillCurrent=()=>true)=>deliverInvitations({batch:batch(),round,save:()=>store.save(),mailer:{send},stillCurrent});
	await assert.rejects(run(()=>false),/geändert/);
	assert.equal(log.length,0);
	assert.deepEqual(await run(),{sent:1,failed:1,uncertain:0});
	assert.deepEqual(log.map(m=>m.to),[a.email,b.email]);
	assert.ok(log[0].text.includes(batch().document.recipients[0].link+'&email=a%2Btest%40sluz.ch'));
	assert.ok(!log[0].text.includes(batch().document.recipients[1].link));
	assert.deepEqual(await run(),{sent:0,failed:0,uncertain:1});
	assert.equal(log.length,3);
	assert.notEqual(log[1].idempotencyKey,log[2].idempotencyKey);
	assert.equal(batch().view.canSend,false);
	assert.equal(publicRound(round,classRecord.students).invitationDelivery,undefined);
});
