const { isSluzEmail, isValidEmail } = require('./matching.js');
const {deadlineEndZurich} = require('./deadlinePolicy');

const RESPONSE_FIELDS = Object.freeze({
	responseId: 'responseId',
	timestamp: 'timestamp',
	roundId: 'roundId',
	name: 'name',
	email: 'email',
	answers: 'answers',
	additionalQuality: 'additionalQuality',
	comment: 'comment'
});
const reachableEndpoints = new Map();

class AssessmentApiClient {
	constructor(config, options = {}) {
		this.config = config;
		this.fetch = options.fetch || global.fetch;
		this.timeoutMs = options.timeoutMs || 15000;
	}

	async checkStatus() {
		await this.request('GET', 'me');
		return { reachable: true, apiUrl: this.getApiUrl(), fallback: this.getApiUrl() !== this.config.apiUrl };
	}
	async mailCapabilities() {
		try {
			const body=await this.request('GET','mail/capabilities');
			if(body.mail?.supported!==true || typeof body.mail.configured!=='boolean' || !Number.isInteger(body.mail.dailyLimit))throw apiError('Der Server hat keinen eindeutigen Mailstatus geliefert.','MAIL_CAPABILITIES_INVALID');
			return body.mail;
		}catch(error){if(error.code==='MAIL_CAPABILITIES_UNSUPPORTED')return {legacy:true,configured:false};throw error;}
	}
	async sendMail(message,idempotencyKey) {
		const attachments=(message.attachments||[]).map(a=>({filename:a.filename,content:Buffer.isBuffer(a.content)?a.content.toString('base64'):a.content}));
		return this.request('POST','mail/send',{idempotencyKey,emailPolicy:'sluz',message:{to:message.to,subject:message.subject,text:message.text,html:message.html,...(attachments.length?{attachments}:{})}});
	}

	getApiUrl() {
		const preference = reachableEndpoints.get(this.config.apiUrl);
		return preference && preference.until > Date.now() ? preference.url : this.config.apiUrl;
	}
	getFormUrl() { return this.getApiUrl().replace(/api$/, ''); }

	async createRound(round, maxResponses) {
		return this.request('PUT', `rounds/${round.externalRoundId}`, {
			title: round.title,
			criteria: round.criteria,
			emailPolicy: 'sluz',
			deadline: round.deadline ? deadlineEndZurich(round.deadline) : null,
			maxResponses
		});
	}


	async registerInvitations(id, hashes) {
		const result = await this.request('PUT', 'rounds/' + id + '/invitations', {hashes});
		if (result.registered !== hashes.length) throw schemaError('Die persönlichen Links wurden nicht bestätigt.');
	}

	async closeRound(id) { return this.request('POST', `rounds/${id}/close`); }
	async reopenRound(id, deadline) { return this.request('POST', `rounds/${id}/reopen`, {deadline:deadlineEndZurich(deadline)}); }
	async deleteRound(id) {
		try { return await this.request('DELETE', `rounds/${id}`); }
		catch (error) { if (error.code === 'ASSESSMENT_ROUND_NOT_FOUND') return { deleted: true }; throw error; }
	}

	async fetchResponses({ externalRoundId, criteria, knownResponseIds = [] }) {
		const body = { responses: [] };
		let cursor = 0;
		for (let page = 0; page < 10; page++) {
			const result = await this.request('GET', `rounds/${externalRoundId}/responses?cursor=${cursor}`);
			if (!Array.isArray(result.responses)) throw apiError('Ungültige Antwortliste.', 'ASSESSMENT_API_SCHEMA_INVALID');
			body.responses.push(...result.responses);
			body.closed = result.closed;
			if (!result.nextCursor) break;
			if (!Number.isSafeInteger(result.nextCursor) || result.nextCursor <= cursor || page === 9) throw apiError('Ungültige Seitennavigation.', 'ASSESSMENT_API_SCHEMA_INVALID');
			cursor = result.nextCursor;
		}
		if (!Array.isArray(body.responses)) throw apiError('Die Antwort der Beurteilungs-API enthält keine Antwortliste.', 'ASSESSMENT_API_SCHEMA_INVALID');
		const responses = [];
		const invalidResponses = [];
		let ignoredRoundCount = 0;
		for (let index = 0; index < body.responses.length; index++) {
			const raw = body.responses[index];
			if (raw && String(raw[RESPONSE_FIELDS.roundId] || '') !== externalRoundId) {
				ignoredRoundCount++;
				continue;
			}
			try {
				responses.push(validateResponse(raw, externalRoundId, criteria));
			} catch (error) {
				invalidResponses.push({ index, responseId: safeResponseId(raw), reason: error.message });
			}
		}
		const known = new Set(knownResponseIds.map(String));
		return { responses: responses.filter(r => !known.has(r.externalResponseId)), invalidResponses, ignoredRoundCount, closed: body.closed };
	}

	async request(method, resource, payload) {
		const preferred = this.getApiUrl();
		try { return await this.performRequest(preferred, method, resource, payload); }
		catch (error) {
			const recoverable = ['ASSESSMENT_API_NETWORK_ERROR', 'ASSESSMENT_API_TIMEOUT', 'ASSESSMENT_API_INVALID_JSON', 'ASSESSMENT_API_UNAVAILABLE'].includes(error.code);
			const alternative = preferred === this.config.apiUrl ? this.config.fallbackApiUrl : this.config.apiUrl;
			if (!recoverable || !alternative || alternative === preferred) throw error;
			const result = await this.performRequest(alternative, method, resource, payload);
			reachableEndpoints.set(this.config.apiUrl, {url:alternative, until:Date.now()+10*60*1000});
			return result;
		}
	}

	async performRequest(apiUrl, method, resource, payload) {
		const controller = new AbortController();
		const timer = setTimeout(() => controller.abort(), this.timeoutMs);
		let response;
		try {
			const request = buildRequest({...this.config, apiUrl}, method, resource, payload);
			response = await this.fetch(request.url, {
				method: request.method,
				headers: request.headers,
				body: request.body,
				signal: controller.signal,
				redirect: 'error'
			});
		} catch (error) {
			if (error && error.name === 'AbortError') throw apiError('Zeitüberschreitung beim Abrufen der mündlichen Beurteilungen.', 'ASSESSMENT_API_TIMEOUT');
			throw apiError('Die Beurteilungs-API ist derzeit nicht erreichbar.', 'ASSESSMENT_API_NETWORK_ERROR');
		} finally {
			clearTimeout(timer);
		}
		let body;
		try {
			body = await response.json();
		} catch (error) {
			throw apiError('Die Beurteilungs-API hat keine gültige JSON-Antwort geliefert.', 'ASSESSMENT_API_INVALID_JSON');
		}
		if (response.status === 401 || response.status === 403) throw apiError('Der Lehrerzugang ist abgelaufen oder wurde widerrufen.', 'ASSESSMENT_API_UNAUTHORIZED');
		if(response.status===404 && body?.error==='not_found' && resource==='mail/capabilities')throw apiError('Alter Server ohne Cloudmail.','MAIL_CAPABILITIES_UNSUPPORTED');
		if(resource==='mail/send' && !response.ok){
			const messages={mail_daily_limit:'Das gemeinsame Cloud-Tageslimit von 200 Mails ist erreicht.',mail_delivery_uncertain:'Der Versandstatus ist unklar. Vor einem erneuten Versand den Brevo-Versandverlauf prüfen.',mail_provider_rejected:'Brevo hat den Versand abgelehnt.',mail_failed:'Dieser Versandversuch ist fehlgeschlagen.',mail_not_configured:'Cloudmail ist nicht eingerichtet.',mail_key_conflict:'Der Versandauftrag wurde verändert.'};
			const code=body?.error==='mail_daily_limit'?'MAIL_DAILY_LIMIT':body?.error==='mail_provider_rejected'?'MAIL_PROVIDER_REJECTED':'MAIL_CLOUD_ERROR';
			throw apiError(messages[body?.error]||'Cloudversand fehlgeschlagen.',code);
		}
		if (response.status === 404 && body?.error === 'not_found' && resource.endsWith('/invitations')) throw apiError('Der Server unterstützt persönliche Links noch nicht. Bitte den Umfrage-Worker aktualisieren.', 'ASSESSMENT_API_UPDATE_REQUIRED');
		if (response.status === 404 && body?.error === 'not_found' && resource.endsWith('/reopen')) throw apiError('Die Online-Umfrage unterstützt das Wiederöffnen noch nicht. Die Runde bleibt geschlossen; gespeicherte Antworten bleiben erhalten.', 'ASSESSMENT_API_UPDATE_REQUIRED');
		if (response.status === 404) throw apiError('Die Online-Runde wurde nicht gefunden oder bereits gelöscht.', 'ASSESSMENT_ROUND_NOT_FOUND');
		if (response.status >= 500) throw apiError('Die Beurteilungs-API ist vorübergehend nicht verfügbar.', 'ASSESSMENT_API_UNAVAILABLE');
		if (!response.ok) throw apiError(publicApiMessage(body), 'ASSESSMENT_API_HTTP_ERROR');
		if (!body || body.success !== true) throw apiError(publicApiMessage(body), 'ASSESSMENT_API_REJECTED');
		return body;
	}
}

function buildRequest(config, method, resource, payload) {
	return {
		url: `${config.apiUrl.replace(/\/$/, '')}/teacher/${resource}`,
		method,
		headers: { 'Content-Type': 'application/json', Accept: 'application/json', Authorization: `Bearer ${config.teacherToken}` },
		body: payload === undefined ? undefined : JSON.stringify(payload)
	};
}

function validateResponse(raw, externalRoundId, criteria) {
	if (!raw || typeof raw !== 'object' || Array.isArray(raw)) throw schemaError('Antwort ist kein Objekt.');
	const externalResponseId = String(raw[RESPONSE_FIELDS.responseId] || '').trim();
	if (!externalResponseId || externalResponseId.length > 200) throw schemaError('responseId fehlt oder ist ungültig.');
	const timestamp = String(raw[RESPONSE_FIELDS.timestamp] || '').trim();
	if (!timestamp || Number.isNaN(Date.parse(timestamp))) throw schemaError('timestamp fehlt oder ist ungültig.');
	if (String(raw[RESPONSE_FIELDS.roundId] || '') !== externalRoundId) throw schemaError('roundId stimmt nicht mit der Runde überein.');
	const name = String(raw[RESPONSE_FIELDS.name] || '').trim();
	if (!name || name.length > 200) throw schemaError('Name fehlt oder ist ungültig.');
	const email = String(raw[RESPONSE_FIELDS.email] || '').trim();
	// Historical class responses may predate the school-only address policy.
	const validEmail = raw.invitationHash === undefined ? isValidEmail : isSluzEmail;
	if (email.length > 254 || !validEmail(email)) throw schemaError('E-Mail-Adresse fehlt oder ist ungültig.');
	if (raw.invitationHash !== undefined && (typeof raw.invitationHash !== 'string' || !/^[a-f0-9]{64}$/.test(raw.invitationHash))) {
		throw schemaError('Ungültige persönliche Zuordnung.');
	}
	const sourceAnswers = raw[RESPONSE_FIELDS.answers];
	if (!sourceAnswers || typeof sourceAnswers !== 'object' || Array.isArray(sourceAnswers)) throw schemaError('Bewertungswerte fehlen.');
	const answers = {};
	for (const criterion of Array.isArray(criteria) ? criteria : []) {
		const value = Number(sourceAnswers[criterion.id]);
		if (!Number.isInteger(value) || value < 1 || value > 5) throw schemaError(`Bewertungswert für ${criterion.id} ist ungültig.`);
		answers[criterion.id] = value;
	}
	const additionalQuality = raw[RESPONSE_FIELDS.additionalQuality];
	if (additionalQuality !== undefined && additionalQuality !== null && typeof additionalQuality !== 'string') throw schemaError('Zusätzliche Qualität ist ungültig.');
	const comment = raw[RESPONSE_FIELDS.comment];
	if (comment !== undefined && comment !== null && typeof comment !== 'string') throw schemaError('Kommentar ist ungültig.');
	return { ...(raw.invitationHash ? {invitationHash:raw.invitationHash} : {}), externalResponseId, timestamp, externalRoundId, name, email, answers, additionalQuality: String(additionalQuality || '').trim(), comment: String(comment || '').trim() };
}

function safeResponseId(raw) {
	return raw && typeof raw === 'object' ? String(raw[RESPONSE_FIELDS.responseId] || '').slice(0, 200) : '';
}

function publicApiMessage(body) {
	const code = body && typeof body.error === 'string' ? body.error : '';
	if (code === 'unauthorized') return 'Der API-Schlüssel wurde abgelehnt.';
	if (code === 'invalid_deadline') return 'Die Abgabefrist muss in der Zukunft und innerhalb der nächsten 90 Tage liegen.';
	if (code === 'invalid_input') return 'Die Angaben zur Umfragerunde sind ungültig. Bitte Titel, Abgabefrist (höchstens 90 Tage) und Klassengrösse prüfen.';
	if (code === 'round_limit') return 'Für diesen Zugang bestehen bereits 200 Umfragerunden. Bitte nicht mehr benötigte Runden entfernen.';
	if (code === 'round_closed') return 'Die Runde ist geschlossen oder die Frist ist abgelaufen.';
	if (['invalid_invitations','invitation_conflict'].includes(code)) return 'Die Klassenliste passt nicht mehr zur Runde. Bitte eine neue Runde erstellen.';
	if (code === 'round_conflict') return 'Die Online-Runde besitzt andere Angaben. Bitte die bestehende Runde öffnen und synchronisieren.';
	return 'Die Beurteilungs-API hat die Anfrage abgelehnt.';
}

function schemaError(message) {
	return apiError(message, 'ASSESSMENT_RESPONSE_INVALID');
}

function apiError(message, code) {
	const error = new Error(message);
	error.code = code;
	return error;
}

module.exports = { AssessmentApiClient, RESPONSE_FIELDS, buildRequest, validateResponse };
