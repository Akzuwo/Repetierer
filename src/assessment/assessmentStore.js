const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const { matchResponse, normalizeEmail, normalizeName, selectLatestResponses } = require('./matching.js');
const {initializeContact,recordSubmission,setManualEmail}=require('./studentContact');

const SCHEMA_VERSION = 3;
const FREQUENCY_SCALE = ['(Fast) nie', 'Ab und zu', 'Manchmal', 'Häufig', 'Sehr häufig'];
const OVERALL_SCALE = ['Mangelhaft', 'Genügend', 'Recht', 'Gut', 'Sehr gut'];
const LEGACY_DEFAULT_CRITERIA_IDS = ['participation', 'preparation', 'quality', 'reliability'];
const DEFAULT_CRITERIA = [
	{ id: 'participation_frequency', label: 'Beteiligung mit Äusserungen', scaleLabels: FREQUENCY_SCALE },
	{ id: 'insufficient_contributions', label: 'Falsch, unbefriedigend oder nicht ausreichend', scaleLabels: FREQUENCY_SCALE },
	{ id: 'original_unsuitable_contributions', label: 'Originell, aber unpassend im Lektionsverlauf', scaleLabels: FREQUENCY_SCALE },
	{ id: 'correct_brief_contributions', label: 'Korrekt, aber stichwortartig', scaleLabels: FREQUENCY_SCALE },
	{ id: 'advancing_contributions', label: 'Passend und im Lektionsverlauf weiterführend', scaleLabels: FREQUENCY_SCALE },
	{ id: 'independent_contributions', label: 'Passend, eigenständig und in eine neue, interessante Richtung führend', scaleLabels: FREQUENCY_SCALE },
	{ id: 'overall_participation', label: 'Teilnahme insgesamt', scaleLabels: OVERALL_SCALE }
];

class AssessmentStore {
	constructor(filePath) {
		this.filePath = filePath;
		this.data = this.read();
	}

	read() {
		try {
			if (!fs.existsSync(this.filePath)) return emptyData();
			return migrate(JSON.parse(fs.readFileSync(this.filePath, 'utf8')));
		} catch (error) {
			const wrapped = new Error('Beurteilungsdaten konnten nicht gelesen werden.');
			wrapped.code = 'ASSESSMENT_DATA_INVALID';
			wrapped.cause = error;
			throw wrapped;
		}
	}

	save() {
		this.data.updatedAt = new Date().toISOString();
		atomicWriteJson(this.filePath, this.data);
	}

	getClassContext(workbookPath, className, sourceStudents) {
		const classRecord = this.ensureClass(workbookPath, className, sourceStudents);
		return clone(classRecord);
	}

	ensureClass(workbookPath, className, sourceStudents) {
		const workbookId = hashPath(workbookPath);
		if (!this.data.workbooks[workbookId]) {
			this.data.workbooks[workbookId] = {
				id: workbookId,
				path: path.resolve(workbookPath),
				classes: {}
			};
		}
		const workbook = this.data.workbooks[workbookId];
		workbook.path = path.resolve(workbookPath);
		const classId = hashValue(`${workbookId}\n${className}`);
		if (!workbook.classes[classId]) {
			workbook.classes[classId] = { id: classId, name: className, students: [], rounds: [] };
		}
		const classRecord = workbook.classes[classId];
		classRecord.name = className;
		syncStudents(classRecord, sourceStudents);
		return classRecord;
	}

	createRound(workbookPath, className, sourceStudents, input) {
		const classRecord = this.ensureClass(workbookPath, className, sourceStudents);
		const title = String(input && input.title || '').trim();
		if (!title) throw validationError('Der Titel der Beurteilungsrunde fehlt.');
		if (classRecord.rounds.some(round => normalizeName(round.title) === normalizeName(title))) {
			throw validationError('Für diese Klasse existiert bereits eine Runde mit diesem Titel.');
		}
		const deadline = normalizeDeadline(input && input.deadline);
		const round = {
			id: crypto.randomUUID(),
			classId: classRecord.id,
			externalRoundId: crypto.randomUUID(),
			cloudStatus: 'pending',
			cloudMaxResponses: Math.min(200, classRecord.students.filter(s => s.active !== false).length),
			title,
			createdAt: new Date().toISOString(),
			deadline,
			criteria: clone(DEFAULT_CRITERIA),
			lastSyncAt: null,
			lastSyncStatus: 'never',
			lastSyncResult: null,
			assessments: {},
			externalResponses: [],
			responseAssignments: {},
			preferredResponseIds: {},
			unmatchedResponses: [],
			duplicates: []
		};
		for (const student of classRecord.students) round.assessments[student.id] = emptyAssessment(student.id);
		classRecord.rounds.unshift(round);
		this.save();
		return clone(round);
	}

	getRound(workbookPath, className, sourceStudents, roundId) {
		const classRecord = this.ensureClass(workbookPath, className, sourceStudents);
		const round = classRecord.rounds.find(item => item.id === roundId);
		if (!round) throw notFoundError('Beurteilungsrunde nicht gefunden.');
		ensureRoundStudents(round, classRecord.students);
		return { classRecord, round };
	}

	setCloudStatus(workbookPath, className, sourceStudents, roundId, status, formUrl) {
		const { round } = this.getRound(workbookPath, className, sourceStudents, roundId);
		round.cloudStatus = status;
		if (formUrl) round.cloudFormUrl = formUrl;
		this.save();
	}

	setDeadline(workbookPath, className, sourceStudents, roundId, deadline) {
		const {round} = this.getRound(workbookPath,className,sourceStudents,roundId);
		round.deadline = normalizeDeadline(deadline);
		this.save();
	}

	deleteRound(workbookPath, className, sourceStudents, roundId) {
		const classRecord = this.ensureClass(workbookPath, className, sourceStudents);
		const index = classRecord.rounds.findIndex(item => item.id === roundId);
		if (index < 0) throw notFoundError('Beurteilungsrunde nicht gefunden.');
		const [round] = classRecord.rounds.splice(index, 1);
		this.save();
		return {
			id: round.id,
			externalRoundId: round.externalRoundId,
			hadSentResults: Object.values(round.assessments || {}).some(assessment => assessment.mailStatus === 'sent')
		};
	}

	applyResponses(workbookPath, className, sourceStudents, roundId, responses, syncDetails = {}) {
		const { classRecord, round } = this.getRound(workbookPath, className, sourceStudents, roundId);
		const known = new Set(round.externalResponses.map(getResponseId));
		let added = 0;
		for (const response of Array.isArray(responses) ? responses : []) {
			const responseId = getResponseId(response);
			if (!responseId || known.has(responseId)) continue;
			round.externalResponses.push(normalizeStoredResponse(response, round.externalRoundId));
			known.add(responseId);
			added++;
		}
		rebuildStudentResponses(classRecord, round);
		round.lastSyncAt = new Date().toISOString();
		round.lastSyncStatus = 'success';
		round.lastSyncResult = {
			added,
			invalid: Number(syncDetails.invalid || 0),
			ignoredRound: Number(syncDetails.ignoredRound || 0)
		};
		this.save();
		return clone(round);
	}

	markSyncFailed(workbookPath, className, sourceStudents, roundId) {
		const { round } = this.getRound(workbookPath, className, sourceStudents, roundId);
		round.lastSyncStatus = 'failed';
		this.save();
	}

	assignResponse(workbookPath, className, sourceStudents, roundId, responseId, studentId) {
		const { classRecord, round } = this.getRound(workbookPath, className, sourceStudents, roundId);
		const response = round.externalResponses.find(item => getResponseId(item) === responseId);
		if (!response) throw notFoundError('Umfrageantwort nicht gefunden.');
		if (!classRecord.students.some(student => student.id === studentId)) throw notFoundError('Schüler nicht gefunden.');
		round.responseAssignments[responseId] = studentId;
		rebuildStudentResponses(classRecord, round);
		this.save();
		return clone(round);
	}

	selectResponse(workbookPath, className, sourceStudents, roundId, responseId) {
		const { classRecord, round } = this.getRound(workbookPath, className, sourceStudents, roundId);
		const response = round.externalResponses.find(item => getResponseId(item) === responseId);
		if (!response) throw notFoundError('Umfrageantwort nicht gefunden.');
		const email = normalizeEmail(response.email);
		if (!email) throw validationError('Die Antwort besitzt keine gültige E-Mail-Zuordnung.');
		round.preferredResponseIds[email] = responseId;
		rebuildStudentResponses(classRecord, round);
		this.save();
		return clone(round);
	}

	saveTeacherAssessment(workbookPath, className, sourceStudents, roundId, studentId, answers, comment, criterionComments, grade) {
		const { round } = this.getRound(workbookPath, className, sourceStudents, roundId);
		const assessment = round.assessments[studentId];
		if (!assessment) throw notFoundError('Schüler nicht gefunden.');
		const normalizedAnswers = {};
		for (const criterion of round.criteria) {
			const value = Number(answers && answers[criterion.id]);
			if (!Number.isInteger(value) || value < 1 || value > 5) {
				throw validationError(`Für „${criterion.label}“ ist ein Wert von 1 bis 5 erforderlich.`);
			}
			normalizedAnswers[criterion.id] = value;
		}
		const normalizedComments = {};
		const sourceComments = criterionComments === undefined ? assessment.teacherCriterionComments || {} : criterionComments;
		if (!sourceComments || typeof sourceComments !== 'object' || Array.isArray(sourceComments)) throw validationError('Die Kriteriumskommentare sind ungültig.');
		for (const criterion of round.criteria) {
			const value = sourceComments[criterion.id] ?? '';
			if (typeof value !== 'string' || value.length > 2000) throw validationError(`Der Kommentar für „${criterion.label}“ darf höchstens 2000 Zeichen enthalten.`);
			if (value.trim()) normalizedComments[criterion.id] = value.trim();
		}
        const calculated = require('./grade').suggestedGrade(round.criteria, normalizedAnswers);
        const finalGrade = grade === undefined ? calculated : grade;
        if (!require('./grade').validGrade(finalGrade)) throw validationError('Die Note muss zwischen 1 und 6 liegen.');
        assessment.teacherGrade = finalGrade;
        assessment.suggestedGrade = calculated;
        assessment.teacherGradeManual = finalGrade !== calculated;
		assessment.teacherAnswers = normalizedAnswers;
		assessment.teacherCriterionComments = normalizedComments;
		assessment.teacherComment = String(comment || '').trim();
		assessment.teacherCompletedAt = new Date().toISOString();
		this.save();
		return clone(round);
	}

	setMailStatus(workbookPath, className, sourceStudents, roundId, studentId, status, details) {
		const { round } = this.getRound(workbookPath, className, sourceStudents, roundId);
		const assessment = round.assessments[studentId];
		if (!assessment) throw notFoundError('Schüler nicht gefunden.');
		assessment.mailStatus = status;
		if(status==='sending' && !assessment.mailDeliveryId)assessment.mailDeliveryId=crypto.randomUUID();
		if(details?.clearDeliveryId)delete assessment.mailDeliveryId;
		assessment.mailAttempts = Number(assessment.mailAttempts || 0) + (details && details.incrementAttempt ? 1 : 0);
		assessment.sentAt = status === 'sent' ? new Date().toISOString() : assessment.sentAt || null;
		assessment.lastMailError = details && details.error ? String(details.error).slice(0, 500) : null;
		this.save();
		return clone(assessment);
	}

	setStudentEmail(workbookPath,className,sourceStudents,sourceId,name,email,expectedEmail) {
		const before=clone(this.data);
		try {
			const cls=this.ensureClass(workbookPath,className,sourceStudents);
			const student=cls.students.find(s=>s.sourceId===sourceId&&s.name===name);
			if(!student)throw notFoundError('Die Schülerzuordnung hat sich geändert. Bitte die Schülerakten erneut öffnen.');
			initializeContact(student,cls);
			if((student.email||'')!==expectedEmail)throw validationError('Die Adresse wurde inzwischen geändert. Bitte die Schülerakte erneut öffnen.');
			setManualEmail(student,email);this.save();return student.email;
		} catch(error) {this.data=before;throw error;}
	}
}

function applyStudentResponse(classRecord, round, studentId, response, method) {
	const assessment = round.assessments[studentId] || emptyAssessment(studentId);
	assessment.studentEmail = normalizeEmail(response.email);
	assessment.studentAnswers = clone(response.answers || {});
	assessment.studentAdditionalQuality = String(response.additionalQuality || '').trim();
	assessment.studentComment = String(response.comment || '').trim();
	assessment.submittedAt = response.timestamp || response.lastSubmittedTime || response.submittedAt || response.createTime || null;
	assessment.externalResponseId = getResponseId(response) || null;
	delete assessment.responseId;
	assessment.matchMethod = method;
	round.assessments[studentId] = assessment;
	const student = classRecord.students.find(item => item.id === studentId);
	if (student && assessment.studentEmail) recordSubmission(student,round.id,response);
}

function rebuildStudentResponses(classRecord, round) {
	const { selected, duplicates } = selectLatestResponses(round.externalResponses, round.preferredResponseIds);
	const unmatched = [];
	for (const response of selected) {
		const responseId = getResponseId(response);
		const manualStudentId = round.responseAssignments[responseId];
		const invited = response.invitationHash && round.invitationStudents?.[response.invitationHash];
		const match = manualStudentId ? { status: 'matched', studentId: manualStudentId, method: 'manual' }
			: response.invitationHash ? { status: invited ? 'matched' : 'unmatched', studentId: invited, method: 'invitation' }
			: matchResponse(response, classRecord.students);
		if (match.status !== 'matched' || !classRecord.students.some(student => student.id === match.studentId)) {
			unmatched.push(Object.assign({}, response, { candidateIds: match.candidateIds || [] }));
			continue;
		}
		if (invited) response.name = classRecord.students.find(s=>s.id===invited)?.name || response.name;
		applyStudentResponse(classRecord, round, match.studentId, response, match.method);
	}
	round.unmatchedResponses = unmatched;
	round.duplicates = duplicates;
}

function syncStudents(classRecord, sourceStudents) {
	const incoming = Array.isArray(sourceStudents) ? sourceStudents : [];
	const used=new Set();
	const exact=new Map();
	for(const source of incoming){
		const match=classRecord.students.find(item=>!used.has(item.id)&&item.sourceId===Number(source.id)&&normalizeName(item.name)===normalizeName(source.name));
		if(match){exact.set(source,match);used.add(match.id);}
	}
	for (const source of incoming) {
		const sourceId = Number(source.id);
		const normalized = normalizeName(source.name);
		let student = exact.get(source);
		if (!student && incoming.filter(item=>normalizeName(item.name)===normalized).length===1) {
			const candidates=classRecord.students.filter(item=>!used.has(item.id)&&normalizeName(item.name)===normalized);
			if(candidates.length===1)student=candidates[0];
		}
		if (!student) {
			student = { id: crypto.randomUUID(), sourceId, name: String(source.name), email: '', emailHistory: [] };
			classRecord.students.push(student);
		} else {
			student.sourceId = sourceId;
			student.name = String(source.name);
		}
		used.add(student.id);
	}
	classRecord.students.forEach(student => { student.active = used.has(student.id); });
	classRecord.students = classRecord.students.filter(student => student.active || student.emailHistory?.length || classRecord.rounds.some(round => round.assessments[student.id]));
}

function ensureRoundStudents(round, students) {
	if (!round.assessments) round.assessments = {};
	for (const student of students) {
		if (student.active !== false && !round.assessments[student.id]) round.assessments[student.id] = emptyAssessment(student.id);
	}
}

function emptyAssessment(studentId) {
	return {
		studentId,
		studentEmail: '',
		studentAnswers: null,
		teacherAnswers: null,
		studentAdditionalQuality: '',
		studentComment: '',
		teacherComment: '',
		teacherCriterionComments: {},
		submittedAt: null,
		teacherCompletedAt: null,
		mailStatus: 'not_sent',
		sentAt: null,
		lastMailError: null,
		mailAttempts: 0
	};
}

function emptyData() {
	return { schemaVersion: SCHEMA_VERSION, updatedAt: null, workbooks: {} };
}

function migrate(input) {
	if (!input || typeof input !== 'object') return emptyData();
	if (!input.schemaVersion) input.schemaVersion = 1;
	if (input.schemaVersion > SCHEMA_VERSION) throw new Error('Neuere Beurteilungsdatenversion wird nicht unterstützt.');
	if (!input.workbooks || typeof input.workbooks !== 'object') input.workbooks = {};
	for (const workbook of Object.values(input.workbooks)) {
		if (!workbook.classes) workbook.classes = {};
		for (const classRecord of Object.values(workbook.classes)) {
			if (!Array.isArray(classRecord.students)) classRecord.students = [];
			if (!Array.isArray(classRecord.rounds)) classRecord.rounds = [];
			for (const round of classRecord.rounds) {
				round.classId = round.classId || classRecord.id;
				round.externalRoundId = round.externalRoundId || createExternalRoundId(classRecord.name, round.title, round.id);
				if (!round.criteria) round.criteria = clone(DEFAULT_CRITERIA);
				if (!round.assessments) round.assessments = {};
				if (shouldUpgradeEmptyLegacyRound(round)) round.criteria = clone(DEFAULT_CRITERIA);
				if (!Array.isArray(round.externalResponses)) round.externalResponses = migrateResponses(round, classRecord);
				if (!round.responseAssignments || typeof round.responseAssignments !== 'object') round.responseAssignments = {};
				if (!round.preferredResponseIds || typeof round.preferredResponseIds !== 'object') round.preferredResponseIds = {};
				if (!Array.isArray(round.unmatchedResponses)) round.unmatchedResponses = [];
				if (!Array.isArray(round.duplicates)) round.duplicates = [];
				delete round.form;
				for (const assessment of Object.values(round.assessments)) {
					if (!assessment.teacherCriterionComments || typeof assessment.teacherCriterionComments !== 'object' || Array.isArray(assessment.teacherCriterionComments)) assessment.teacherCriterionComments = {};
					if (typeof assessment.studentAdditionalQuality !== 'string') assessment.studentAdditionalQuality = '';
					if (assessment.mailStatus === 'sending') {
						assessment.mailStatus = 'failed';
						assessment.lastMailError = 'Der vorherige Versand wurde unterbrochen.';
					}
				}
			}
		}
	}
	for(const workbook of Object.values(input.workbooks))for(const cls of Object.values(workbook.classes))for(const student of cls.students)initializeContact(student,cls);
	input.schemaVersion = SCHEMA_VERSION;
	return input;
}

function shouldUpgradeEmptyLegacyRound(round) {
	const ids = Array.isArray(round.criteria) ? round.criteria.map(criterion => criterion.id) : [];
	if (ids.length !== LEGACY_DEFAULT_CRITERIA_IDS.length || ids.some((id, index) => id !== LEGACY_DEFAULT_CRITERIA_IDS[index])) return false;
	if (Array.isArray(round.externalResponses) && round.externalResponses.length) return false;
	return !Object.values(round.assessments || {}).some(assessment => assessment.studentAnswers || assessment.teacherAnswers);
}

function migrateResponses(round, classRecord) {
	const responses = [];
	for (const [studentId, assessment] of Object.entries(round.assessments || {})) {
		const responseId = assessment.externalResponseId || assessment.responseId;
		if (!responseId || !assessment.studentAnswers) continue;
		const student = classRecord.students.find(item => item.id === studentId);
		responses.push({
			externalResponseId: String(responseId),
			timestamp: assessment.submittedAt || round.lastSyncAt || round.createdAt,
			externalRoundId: round.externalRoundId,
			name: student ? student.name : '',
			email: assessment.studentEmail || '',
			answers: clone(assessment.studentAnswers),
			additionalQuality: assessment.studentAdditionalQuality || '',
			comment: assessment.studentComment || ''
		});
		assessment.externalResponseId = String(responseId);
		delete assessment.responseId;
	}
	return responses;
}

function normalizeStoredResponse(response, externalRoundId) {
	return {
		...(response.invitationHash ? {invitationHash:response.invitationHash} : {}),
		externalResponseId: getResponseId(response),
		timestamp: response.timestamp || response.lastSubmittedTime || response.submittedAt || response.createTime || null,
		externalRoundId,
		name: String(response.name || '').trim(),
		email: normalizeEmail(response.email),
		answers: clone(response.answers || {}),
		additionalQuality: String(response.additionalQuality || '').trim(),
		comment: String(response.comment || '').trim()
	};
}

function getResponseId(response) {
	return String(response && (response.externalResponseId || response.responseId) || '');
}

function createExternalRoundId(className, title, id) {
	const suffix = id ? String(id).replace(/[^a-z0-9]/gi, '').slice(0, 6).toLowerCase() : crypto.randomBytes(3).toString('hex');
	return `assessment-${slug(className)}-${slug(title)}-${suffix}`;
}

function slug(value) {
	return normalizeName(value).replace(/\s+/g, '-').replace(/^-+|-+$/g, '').slice(0, 40) || 'runde';
}

function atomicWriteJson(filePath, value) {
	fs.mkdirSync(path.dirname(filePath), { recursive: true });
	const tempPath = `${filePath}.${process.pid}.${Date.now()}.tmp`;
	try {
		fs.writeFileSync(tempPath, JSON.stringify(value, null, 2), { encoding: 'utf8', mode: 0o600 });
		fs.renameSync(tempPath, filePath);
	} finally {
		if (fs.existsSync(tempPath)) fs.unlinkSync(tempPath);
	}
}

function normalizeDeadline(value) {
	if (!value) return null;
	const text = String(value).trim();
	if (!/^\d{4}-\d{2}-\d{2}$/.test(text) || Number.isNaN(Date.parse(`${text}T00:00:00Z`))) {
		throw validationError('Die Abgabefrist ist ungültig.');
	}
	return text;
}

function hashPath(value) {
	const resolved = path.resolve(String(value || ''));
	return hashValue(process.platform === 'win32' ? resolved.toLowerCase() : resolved);
}

function hashValue(value) {
	return crypto.createHash('sha256').update(String(value)).digest('hex').slice(0, 24);
}

function validationError(message) {
	const error = new Error(message);
	error.code = 'VALIDATION_ERROR';
	return error;
}

function notFoundError(message) {
	const error = new Error(message);
	error.code = 'NOT_FOUND';
	return error;
}

function clone(value) {
	return JSON.parse(JSON.stringify(value));
}

const sharedStores=new Map();
function getSharedAssessmentStore(filePath){
 const key=path.resolve(filePath);
 if(!sharedStores.has(key))sharedStores.set(key,new AssessmentStore(filePath));
 return sharedStores.get(key);
}
module.exports = {
	getSharedAssessmentStore,
	AssessmentStore,
	DEFAULT_CRITERIA,
	SCHEMA_VERSION,
	atomicWriteJson,
	createExternalRoundId,
	emptyAssessment,
	hashPath,
	migrate
};
