const test = require('node:test');
const assert = require('node:assert/strict');
const { deliverRound } = require('../src/assessment/assessmentDelivery.js');
const { buildResultMessage, escapeHtml } = require('../src/assessment/mailTemplates.js');
const { createSmtpMailer } = require('../src/assessment/smtpMailer.js');

function data() {
	const students = [{ id: 'a', name: 'Anna <Müller>' }, { id: 'b', name: 'Max Muster' }];
	const base = email => ({ studentEmail: email, studentAnswers: { c: 4 }, teacherAnswers: { c: 3 }, studentAdditionalQuality: '<b>Fachwissen</b>', studentComment: '<script>', teacherComment: '& gut', mailStatus: 'not_sent' });
	return {
		classRecord: { students },
		round: { id: 'r', title: 'HS 2026', criteria: [{ id: 'c', label: 'Qualität' }], assessments: { a: base('anna@sluz.ch'), b: base('max@sluz.ch') } }
	};
}

test('escaped HTML enthält keine ungefilterten Schülerdaten', () => {
	const { classRecord, round } = data();
	round.assessments.a.teacherCriterionComments = { c: 'Gut <script>alert(1)</script> & weiter so' };
	const message = buildResultMessage({ student: classRecord.students[0], assessment: round.assessments.a, round, sender: { fromName: 'Lehrer', fromEmail: 'lehrer@example.ch' } });
	assert.match(message.html, /Anna &lt;Müller&gt;/);
	assert.match(message.html, /&lt;b&gt;Fachwissen&lt;\/b&gt;/);
	assert.doesNotMatch(message.html, /<script>/);
	assert.match(message.text, /Kommentar Lehrer: Gut <script>alert\(1\)<\/script> & weiter so/);
	assert.match(message.html, /Gut &lt;script&gt;alert\(1\)&lt;\/script&gt; &amp; weiter so/);
	assert.equal(escapeHtml('A&B'), 'A&amp;B');
	assert.throws(() => buildResultMessage({ student: classRecord.students[0], assessment: { studentEmail: 'x' }, round, sender: {} }), /ungültig/);
});

test('partieller SMTP-Fehler bleibt pro Schüler gespeichert', async () => {
	const { classRecord, round } = data();
	const statuses = [];
	const result = await deliverRound({
		classRecord, round,
		buildMessage: student => ({ to: student.id }),
		send: async message => { if (message.to === 'b') { const error = new Error('secret'); error.code = 'ETIMEDOUT'; throw error; } },
		updateStatus: async (studentId, status) => { round.assessments[studentId].mailStatus = status; statuses.push([studentId, status]); }
	});
	assert.equal(result.sent, 1);
	assert.equal(result.failed, 1);
	assert.equal(round.assessments.a.mailStatus, 'sent');
	assert.equal(round.assessments.b.mailStatus, 'failed');
	assert.deepEqual(statuses.filter(entry => entry[0] === 'a').map(entry => entry[1]), ['sending', 'sent']);
});

test('Retry sendet nur fehlgeschlagene Mails erneut', async () => {
	const { classRecord, round } = data();
	round.assessments.a.mailStatus = 'sent';
	round.assessments.b.mailStatus = 'failed';
	const sent = [];
	await deliverRound({ classRecord, round, mode: 'failed_only', buildMessage: student => student, send: async student => sent.push(student.id), updateStatus: async (id, status) => { round.assessments[id].mailStatus = status; } });
	assert.deepEqual(sent, ['b']);
});

test('SMTP-Adapter übergibt Brevo-Konfiguration und Nachrichten an Nodemailer', async () => {
	let transportOptions;
	let sentMessage;
	const fakeNodemailer = { createTransport(options) { transportOptions = options; return { verify: async () => true, sendMail: async message => { sentMessage = message; return { accepted: [message.to] }; } }; } };
	const mailer = createSmtpMailer({ host: 'smtp-relay.brevo.com', port: 587, secure: false, user: 'u', password: 'p' }, fakeNodemailer);
	assert.equal(await mailer.verify(), true);
	await mailer.send({ to: 'anna@sluz.ch' });
	assert.equal(transportOptions.auth.pass, 'p');
	assert.equal(sentMessage.to, 'anna@sluz.ch');
});

test('Resultatmails use only the fixed sender, even with an old Gmail configuration', async () => {
	const {classRecord, round} = data();
	const oldSender = {fromName:'Alter Lehrername', fromEmail:'timowigger8@gmail.com'};
	const message = buildResultMessage({student:classRecord.students[0],assessment:round.assessments.a,round,sender:oldSender});
	assert.deepEqual(message.from, {name:'Philosophie Mündlich beurteilung',address:'no-reply@akzuwo.ch'});
	assert.match(message.text, /Freundliche Grüsse\nPhilosophie Mündlich beurteilung$/);
	const visible = require('../src/assessment/integrationConfig').publicBrevoConfig({host:'smtp-relay.brevo.com',port:587,...oldSender});
	assert.equal(visible.fromEmail, 'no-reply@akzuwo.ch');
	assert.equal(visible.fromName, 'Philosophie Mündlich beurteilung');
	// Compose a real MIME message and SMTP envelope without contacting a server.
	const result = await require('nodemailer').createTransport({streamTransport:true,buffer:true,newline:'unix'}).sendMail(message);
	assert.equal(result.envelope.from, 'no-reply@akzuwo.ch');
	assert.deepEqual(result.envelope.to, ['anna@sluz.ch']);
	assert.match(result.message.toString(), /<no-reply@akzuwo\.ch>/);
	assert.doesNotMatch(result.message.toString(), /timowigger8@gmail\.com|Alter Lehrername/);
});


test('invitation exposes the exact standalone round URL',()=>{
 const url='https://example.ch/app/services/repetierer/?round=fixture';
 const invitation=require('../src/assessment/mailTemplates').buildInvitation({title:'Fixture',deadline:null},url);
 assert.equal(invitation.url,url);assert.equal(new URL(invitation.url).searchParams.get('round'),'fixture');
 assert.equal(invitation.url.includes('\n'),false);
});

test('Versand beachtet die korrigierte Adresse und verweigert private Adressen auch beim Retry', async () => {
	const {classRecord,round} = data();
	classRecord.students[0].email = 'korrigiert@sluz.ch';
	round.assessments.a.studentEmail = 'legacy@example.invalid';
	round.assessments.b.mailStatus = 'sent';
	const sent = [];
	const options = {classRecord,round,buildMessage:(student,assessment)=>buildResultMessage({student,assessment,round}),
		send:async message=>sent.push(message.to),updateStatus:async()=>{}};
	await deliverRound(options);
	assert.deepEqual(sent,['korrigiert@sluz.ch']);
	assert.equal(round.assessments.a.studentEmail,'legacy@example.invalid');
	round.assessments.a.mailStatus = 'failed';
	classRecord.students[0].email = 'a@example.invalid';
	assert.equal((await deliverRound({...options,mode:'failed_only'})).failed,1);
	assert.deepEqual(sent,['korrigiert@sluz.ch']);
});
