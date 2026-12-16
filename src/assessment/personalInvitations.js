const { createHmac, createHash, randomUUID } = require('node:crypto');
const { isSluzEmail, normalizeEmail } = require('./matching');
const sha256 = value => createHash('sha256').update(value).digest('hex');

function personalInvitations({ classRecord, round, config, formUrl }) {
	if (round.cloudStatus !== 'open') throw new Error('Persönliche Links sind nur bei offenen Runden verfügbar.');
	const base = new URL(formUrl);
	if (base.protocol !== 'https:' || base.search || base.hash || base.username || base.password) throw new Error('Ungültige Umfrageadresse.');
	const students = classRecord.students.filter(student => student.active !== false);
	const addresses = students.map(student => normalizeEmail(student.email));
	const mapping = {};
	const rows = students.map((student, index) => {
		const token = createHmac('sha256', config.teacherToken)
			.update(JSON.stringify(['repetierer-invite-v1', round.externalRoundId, student.id])).digest('base64url');
		mapping[sha256(token)] = student.id;
		const email = addresses[index];
		const issue = !isSluzEmail(email) ? 'SLUZ-Adresse fehlt'
			: addresses.indexOf(email) !== addresses.lastIndexOf(email) ? 'Adresse doppelt' : '';
		const status = round.invitationDelivery?.[student.id]?.status || 'pending';
		return { id:student.id, name:student.name, link:base.href + '#invite=' + token, email, issue, status };
	});
	const document = {version:1, className:classRecord.name, roundTitle:round.title,
		recipients:rows.map(({name,link}) => ({ name, link }))};
	const revision = sha256(JSON.stringify([document, rows]));
	const pending = rows.filter(row => ['pending','failed'].includes(row.status));
	const view = {rows, revision, pending:pending.length, canSend:pending.length > 0 && rows.every(row => !row.issue)};
	return { mapping, document, view, pending };
}

async function deliverInvitations({ batch, round, mailer, save, stillCurrent }) {
	if (!batch.view.canSend) throw new Error('Bitte zuerst für alle Personen eindeutige SLUZ-Adressen hinterlegen.');
	round.invitationDelivery ||= {};
	const result = {sent:0, failed:0, uncertain:0};
	for (const row of batch.pending) {
		if (!stillCurrent()) throw new Error('Die Klasse oder die Empfängerliste hat sich geändert. Bitte die Links erneut öffnen.');
		const url = new URL(row.link);
		const params = new URLSearchParams(url.hash.slice(1));
		params.set('email', row.email);
		url.hash = params.toString();
		const delivery = {status:'sending', id:randomUUID()};
		round.invitationDelivery[row.id] = delivery;
		save();
		try {
			await mailer.send({
				to:row.email, idempotencyKey:delivery.id,
				subject:'Selbstbeurteilung Mündliche Mitarbeit – ' + round.title,
				text:['Guten Tag ' + row.name, '', 'Bitte fülle deine Selbstbeurteilung für «' + round.title + '» aus.',
					'Dieser Link ist nur für dich bestimmt und gilt für eine Abgabe.', '', url.href,
					'', 'Freundliche Grüsse', 'Deine Lehrperson'].join('\n')
			});
			delivery.status = 'sent';
		} catch (error) {
			// Never automatically resend after a timeout, crash or ambiguous provider response.
			delivery.status = ['MAIL_DAILY_LIMIT','MAIL_PROVIDER_REJECTED','EENVELOPE','EAUTH','ECONNECTION'].includes(error.code) ? 'failed' : 'uncertain';
		}
		save();
		result[delivery.status]++;
	}
	return result;
}

module.exports = { personalInvitations, deliverInvitations };
