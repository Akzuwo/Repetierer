const {suggestedGrade} = require('../src/assessment/grade');
const notify = require('./notifications');
const roundNoticeSignatures = new Set();
const { ipcRenderer } = require('electron');
const assessmentMotion = require('./uiMotion.js');
const {deadlineBounds,validateDeadline,zurichDate,DAY} = require('../src/assessment/deadlinePolicy');

const elements = {
	view: document.getElementById('assessment-view'),
	body: document.getElementById('assessment-body'),
	heading: document.getElementById('assessment-heading'),
	classPicker: document.getElementById('assessment-class-picker'),
	classList: document.getElementById('assessment-class-list'),
	header: document.getElementById('assessment-header'),
	addRound: document.getElementById('assessment-add-round-btn'),
	createModal: document.getElementById('assessment-create-modal'),
	createForm: document.querySelector('#assessment-create-modal form'),
	createButton: document.getElementById('assessment-create-round-btn'),
	createCancel: document.getElementById('assessment-create-cancel'),
	roundTitle: document.getElementById('assessment-round-title'),
	deadline: document.getElementById('assessment-round-deadline'),
	back: document.getElementById('assessment-back-btn'),
	operationStatus: document.getElementById('assessment-operation-status'),
	classPanel: document.getElementById('class'),
	repetition: document.getElementById('repetition'),
	stats: document.getElementById('stats-view'),
	sessionHeader: document.getElementById('session-header'),
	participation: document.getElementById('participation-view'),
	sessionEmpty: document.getElementById('session-empty-view'),
	title: document.getElementById('title'),
	drawer: document.getElementById('drawer'),
	drawerScrim: document.getElementById('drawer-scrim'),
	drawerToggle: document.getElementById('drawer-toggle'),
	repetitionNav: document.getElementById('repetition-nav-btn'),
	assessmentNav: document.getElementById('assessment-nav-btn'),
	settings: document.getElementById('settings-btn'),
	assessmentConfigStatus: document.getElementById('assessment-config-status'),
	assessmentApiStatus: document.getElementById('assessment-api-status'),
	assessmentConfigImport: document.getElementById('assessment-config-import-btn'),
	assessmentConfigRemove: document.getElementById('assessment-config-remove-btn'),
	brevoStatus: document.getElementById('brevo-status'),
	brevoImport: document.getElementById('brevo-import-btn'),
	brevoRemove: document.getElementById('brevo-remove-btn'),

};

let loadedClasses = [];
let selectedClass = '';
let overview = null;
let roundView = null;
let teacherIndex = 0;
let brevoState = { configured: false };
let integrationRequest=0;
ipcRenderer.on('settings-saved',(_event,settings)=>{
 if(brevoState.mode==='smtp'&&settings.localMailDailyLimit){
  brevoState.dailyLimit=settings.localMailDailyLimit;
  elements.brevoStatus.innerText=`Lokaler SMTP-Versand · Tageslimit ${settings.localMailDailyLimit}`;
 }
});
let busy = false,viewRequest=0,renderedTeacherKey=null;
const teacherDrafts=new Map();
function captureTeacherDraft(){
 if(!renderedTeacherKey || !elements.body.querySelector('.teacher-assessment'))return;
 const ratings={},comments={};
 elements.body.querySelectorAll('[data-teacher-criterion]').forEach(input=>{ratings[input.dataset.teacherCriterion]={value:Number(input.value),rated:input.dataset.rated==='true'};});
 elements.body.querySelectorAll('[data-teacher-comment]').forEach(input=>{comments[input.dataset.teacherComment]=input.value;});
 teacherDrafts.set(renderedTeacherKey,{ratings,comments,grade:document.getElementById('teacher-grade').value,manual:document.getElementById('teacher-grade').dataset.manual==='true',comment:document.getElementById('teacher-comment').value});
}
window.captureAssessmentDraft=captureTeacherDraft;
function teacherKey(student){return JSON.stringify([roundView.filePath||'',selectedClass,roundView.round.id,student.id]);}
const autoSyncErrors = new Set();
ipcRenderer.on('assessment:auto-synced', async (_event,payload) => {
	if(!selectedClass || payload.className!==selectedClass || elements.view.classList.contains('update-hidden'))return;
	autoSyncErrors.delete(`${payload.filePath}:${payload.roundId}`);
	if (elements.body.querySelector('#assessment-points, #assessment-personal')) return;
	if(roundView?.round.id===payload.roundId && (!roundView.filePath || roundView.filePath===payload.filePath)) {
		if(busy)return;
		roundView=payload.view;
		// Background updates must never replace an unfinished teacher assessment,
		// selected response, date field or keyboard focus.
		if(!elements.body.querySelector('.teacher-assessment') && !elements.body.contains(document.activeElement)) renderRound(true);
	} else if(!roundView && !busy && !elements.body.contains(document.activeElement)) {
		const request=viewRequest;
		try {
			const next=await invoke('assessment:get-overview',{className:selectedClass});
			if(request===viewRequest && !roundView && !busy && !elements.view.classList.contains('update-hidden') && !elements.body.contains(document.activeElement)){
				overview=next;
				renderOverview(false);
			}
		}catch{}
	}
});
ipcRenderer.on('assessment:auto-sync-failed',(_event,payload)=>{
	if(payload.className!==selectedClass || elements.view.classList.contains('update-hidden'))return;
	const key=`${payload.filePath}:${payload.roundId}`;
	if(!autoSyncErrors.has(key)) {autoSyncErrors.add(key);notify.warning(`${payload.message} Automatischer Wiederholungsversuch in 30 Sekunden.`,{title:'Synchronisation',key:'assessment-auto-sync'});}
});

ipcRenderer.on('classes', (event, classes) => {
	loadedClasses = Array.isArray(classes) ? classes : [];
	if (!elements.view.classList.contains('update-hidden')) showClassPicker();
});

elements.assessmentNav.addEventListener('click', openAssessment);
elements.repetitionNav.addEventListener('click', openRepetition);
elements.classList.addEventListener('click', event => {
	const button = event.target.closest('[data-assessment-class]');
	if (!button || busy || elements.classPicker.classList.contains('update-hidden')) return;
	selectedClass = button.dataset.assessmentClass;
	loadOverview();
});
elements.back.addEventListener('click', () => {
	if (busy) return;
	if (elements.body.querySelector('#assessment-points')) loadOverview();
	else if (elements.body.querySelector('#assessment-personal')) { viewRequest++; renderRound(); }
	else if (elements.body.querySelector('.teacher-assessment')) renderRound();
	else if (roundView) loadOverview();
	else assessmentMotion.pageChange(() => showClassPicker(selectedClass));
});
elements.addRound.addEventListener('click', openCreateDialog);
elements.createForm.addEventListener('submit', createRound);
elements.createCancel.addEventListener('click', closeCreateDialog);
assessmentMotion.bindDialogControls(elements.createModal, closeCreateDialog, () => busy);

elements.settings.addEventListener('click', loadIntegrationStatuses);
const packageImport = document.getElementById('integration-package-import-btn');
const packageExport = document.getElementById('integration-package-export-btn');
const packageStatus = document.getElementById('integration-package-status');
for (const [button, channel] of [[packageImport,'assessment:config-import'],[packageExport,'assessment:config-export']]) button.addEventListener('click', async () => {
	packageImport.disabled = packageExport.disabled = true;
	packageStatus.textContent = channel.endsWith('export') ? 'Paket wird erstellt …' : 'Paket wird geprüft …';
	try {
		const result = await invoke(channel);
		await loadIntegrationStatuses();
		packageStatus.textContent = '';
		if (!result.cancelled) notify.success(result.exported ? 'Das gemeinsame .repetierer-Paket wurde gespeichert.' : 'Konfiguration importiert. Die Verbindungsanzeigen wurden aktualisiert.',{title:'Integrationen'});
	} catch (error) { packageStatus.textContent = ''; notify.error(error.message,{title:'Integrationen'}); }
	finally {packageImport.disabled = packageExport.disabled = false;}
});
elements.assessmentConfigImport.addEventListener('click', () => integrationAction('assessment:config-import', elements.assessmentConfigStatus, result => {
		loadIntegrationStatuses();
		if (result && result.deleteError) showNotice(result.deleteError, 'warning');
		if (result && result.formWarning) showNotice(result.formWarning, 'warning');
}));
elements.assessmentConfigRemove.addEventListener('click', () => integrationAction('assessment:config-remove', elements.assessmentConfigStatus, loadIntegrationStatuses));
elements.brevoImport.addEventListener('click', () => integrationAction('assessment:config-import', elements.brevoStatus, result => {
		loadIntegrationStatuses();
		if (result && result.deleteError) showNotice(result.deleteError, 'warning');
		if (result && result.formWarning) showNotice(result.formWarning, 'warning');
	}));
elements.brevoRemove.addEventListener('click', () => integrationAction('assessment:brevo-remove', elements.brevoStatus, loadIntegrationStatuses));

async function openAssessment() {
 if(busy && !elements.view.classList.contains('update-hidden')){closeDrawer();return;}
 if(busy){viewRequest++;setBusy(false);}
	if (assessmentMotion.beginPageChange(() => { openAssessment(); })) return;
    window.dismissStudentDossiers?.();
	window.dismissRepetiererSettingsForNavigation?.();
	window.dismissRepetiererExcelEditorForNavigation?.();
	closeDrawer();
	elements.repetitionNav.removeAttribute('aria-current');
	elements.assessmentNav.setAttribute('aria-current', 'page');
	document.getElementById('stats-view-btn').removeAttribute('aria-current');
	document.getElementById('content').classList.remove('session-active');
	elements.classPanel.classList.add('update-hidden');
	elements.repetition.classList.add('update-hidden');
	elements.stats.classList.add('update-hidden');
	elements.sessionHeader.classList.add('update-hidden');
	elements.participation.classList.add('update-hidden');
 document.getElementById('homework-view').classList.add('update-hidden');
	elements.sessionEmpty.classList.add('update-hidden');
 document.getElementById('session-attendance-view').classList.add('update-hidden');
	elements.view.classList.remove('update-hidden');
	assessmentMotion.revealView(elements.view);
	elements.title.innerText = 'Repetierer';
	elements.title.dataset.text = 'Repetierer';
	showClassPicker();
}

function openRepetition() {
 captureTeacherDraft();viewRequest++;setBusy(false);
	if (assessmentMotion.beginPageChange(() => { openRepetition(); })) return;
    window.dismissStudentDossiers?.();
	window.dismissRepetiererSettingsForNavigation?.();
	window.dismissRepetiererExcelEditorForNavigation?.();
	closeDrawer();
	elements.assessmentNav.removeAttribute('aria-current');
	elements.repetitionNav.setAttribute('aria-current', 'page');
	document.getElementById('stats-view-btn').removeAttribute('aria-current');
	elements.view.classList.add('update-hidden');
	elements.stats.classList.add('update-hidden');
	if (typeof window.restoreTeachingSessionView === 'function') window.restoreTeachingSessionView();
	else {
		elements.classPanel.classList.remove('update-hidden');
		elements.repetition.classList.remove('update-hidden');
	}
	elements.title.innerText = 'Repetierer';
	elements.title.dataset.text = 'Repetierer';
}

window.openRepetiererRepetition = openRepetition;

function closeDrawer() {
	assessmentMotion.setDrawerOpen(false);
}

function showClassPicker(restoreClass) {
	captureTeacherDraft();
	viewRequest++;
	selectedClass = '';
	overview = roundView = renderedTeacherKey = null;
	setBusy(false);
	if (elements.createModal.classList.contains('modal-open')) closeCreateDialog();
	elements.body.replaceChildren();
	toggle(elements.classPicker, true);
	toggle(elements.header, false);
	toggle(elements.body, false);
	toggle(elements.addRound, false);
	const hasClasses = loadedClasses.length > 0;
	toggle(elements.classList, hasClasses);
	toggle(document.getElementById('assessment-file-empty'), !hasClasses);
	toggle(document.getElementById('assessment-source'), hasClasses);
	document.getElementById('assessment-source-label').textContent = document.getElementById('session-source-label').textContent;
	document.getElementById('assessment-class-description').textContent = hasClasses
		? 'Wähle eine Klasse für die mündliche Mitarbeit.'
		: 'Lade deine Klassen, um die mündliche Mitarbeit zu beurteilen.';
	const buttons = loadedClasses.map(name => {
		const button = document.createElement('button');
		button.type = 'button';
		button.className = 'btn-2';
		button.dataset.assessmentClass = name;
		button.textContent = name;
		return button;
	});
	elements.classList.firstElementChild.replaceChildren(...buttons);
	elements.classList.scrollTop = 0;
	buttons.find(button => button.dataset.assessmentClass === restoreClass)?.focus();
}

async function loadOverview() {
 captureTeacherDraft();roundView=null;renderedTeacherKey=null;const request=++viewRequest,className=selectedClass;
	toggle(elements.classPicker, false);
	toggle(elements.header, true);
	toggle(elements.body, true);
	elements.heading.textContent = `${className} · Beurteilungsrunden`;
	setBusy(true, 'Beurteilungsrunden werden geladen …', true, 'overview');
	try {
		const result=await invoke('assessment:get-overview', {className});
  if(request!==viewRequest || className!==selectedClass || elements.view.classList.contains('update-hidden'))return;
  overview=result;renderOverview();
	} catch (error) {
		if(request===viewRequest)renderError(error.message);
	} finally {
		if(request===viewRequest)setBusy(false);
	}
}

function roundDeadlineLabel(round) {
	if (round.deadline) return `Abgabe ${formatDate(round.deadline)}`;
	return round.cloudStatus && round.cloudStatus !== 'archived' ? 'Abgabefrist von 30 Tagen' : 'Keine Abgabefrist';
}

function renderOverview(animate = true) {
	if (animate && assessmentMotion.beginPageChange(() => renderOverview(false))) return;
	if (!overview || !selectedClass) return;
	roundView = null;
	elements.heading.innerText = `${overview.name} · Beurteilungsrunden`;
	toggle(elements.addRound, true);
	const rounds = overview.rounds.map(round => `
		<button class="assessment-round-card" data-round-id="${escapeAttribute(round.id)}">
			<span><strong>${escapeHtml(round.title)}</strong><small>${escapeHtml(roundDeadlineLabel(round))}</small></span>
			<span class="assessment-round-counts"><b>${round.selfCount}/${round.studentCount}</b> Selbst · <b>${round.teacherCount}/${round.studentCount}</b> Lehrer · <b>${round.sentCount}/${round.studentCount}</b> Versand</span>
		</button>`).join('');
	elements.body.innerHTML = `
		<div class="assessment-toolbar"><button type="button" class="btn-2" id="assessment-points-btn">Mündliche Punkte</button></div>
		<section class="assessment-round-list" aria-label="Beurteilungsrunden">
			${rounds || '<p class="assessment-empty">Für diese Klasse gibt es noch keine Beurteilungsrunde.</p>'}
		</section>`;
	document.getElementById('assessment-points-btn').onclick = () => openClassDetail(false);
	elements.body.querySelectorAll('[data-round-id]').forEach(button => button.addEventListener('click', () => openRound(button.dataset.roundId)));
}

async function openClassDetail(personal) {
	if (busy) return;
	const request = ++viewRequest;
	const args = {className:selectedClass, roundId:roundView?.round.id};
	setBusy(true, personal ? 'Persönliche Links werden erstellt …' : 'Mündliche Punkte werden geladen …');
	try {
		const data = await invoke(personal ? 'assessment:personal-links' : 'assessment:points', args);
		if (request !== viewRequest || elements.view.classList.contains('update-hidden')) return;
		assessmentMotion.pageChange(() => {
			if (request !== viewRequest) return;
			elements.body.scrollTop = 0;
			toggle(elements.addRound, false);
			if (personal) renderPersonalLinks(data, args);
			else renderClassPoints(data);
			elements.heading.focus({preventScroll:true});
		});
	} catch (error) {
		if (request === viewRequest) showNotice(error.message, 'error');
	} finally {
		if (request === viewRequest) setBusy(false);
	}
}

function renderClassPoints(students) {
	elements.heading.textContent = selectedClass + ' · Mündliche Punkte';
	const date = new Intl.DateTimeFormat('de-CH', {day:'2-digit',month:'2-digit',year:'2-digit'});
	const rows = students.map(student => {
		const sessions = new Map();
		for (const entry of student.entries) {
			if (!sessions.has(entry.sessionDate)) sessions.set(entry.sessionDate, []);
			sessions.get(entry.sessionDate).push(entry.points);
		}
		const values = [...sessions].sort(([a],[b]) => Date.parse(b) - Date.parse(a)).map(([day,points]) =>
			`<span class="points-session"><time>${Number.isFinite(Date.parse(day)) ? date.format(new Date(day)) : 'Ohne Datum'}</time> ${points.map(escapeHtml).join(' · ')}</span>`);
		return `<tr><th scope="row">${escapeHtml(student.studentName)}</th>
			<td><div class="points-values">${values.join('') || '–'}</div></td>
			<td>${student.ratingCount}</td><td>${student.ratingCount ? student.averagePoints.toFixed(2) : '–'}</td></tr>`;
	}).join('');
	elements.body.innerHTML = `<table id="assessment-points" class="assessment-class-table">
		<thead><tr><th>Name</th><th>Punkte pro Unterrichtsstunde</th><th>Anzahl</th><th>Ø Punkte</th></tr></thead>
		<tbody>${rows}</tbody></table>`;
}

function renderPersonalLinks(data, args) {
	elements.heading.textContent = selectedClass + ' · Persönliche Links';
	const status = {sent:'Gesendet', failed:'Fehlgeschlagen', uncertain:'Versand unklar', sending:'Versand unklar', pending:'Offen'};
	const rows = data.rows.map(row => `<tr><th scope="row">${escapeHtml(row.name)}</th>
		<td><input type="text" readonly aria-label="Link für ${escapeAttribute(row.name)}" value="${escapeAttribute(row.link)}"></td>
		<td>${escapeHtml(row.email || '–')}${row.issue ? '<small>' + escapeHtml(row.issue) + '</small>' : ''}</td>
		<td>${status[row.status] || '–'}</td></tr>`).join('');
	const hint = data.rows.some(row=>row.issue) ? 'Für den Direktversand braucht jede Person eine eigene SLUZ-Adresse. Du kannst sie in der Schülerakte ergänzen.'
		: !brevoState.configured ? 'Für den Direktversand bitte den E-Mail-Versand in den Einstellungen einrichten.'
		: 'Jede Person erhält nur ihren eigenen Link. Bereits verschickte und unklare Sendungen werden übersprungen.';
	elements.body.innerHTML = `<section id="assessment-personal">
		<h3>${escapeHtml(roundView.round.title)}</h3>
		<div class="assessment-toolbar">
			<button type="button" class="btn-2" id="personal-copy">Liste als JSON kopieren</button>
			<button type="button" class="btn-1" id="personal-send" ${data.canSend && brevoState.configured ? '' : 'disabled'}>Links per E-Mail senden (${data.pending})</button>
		</div><p>${escapeHtml(hint)}</p>
		<table class="assessment-class-table"><thead><tr><th>Name</th><th>Persönlicher Link</th><th>SLUZ-Adresse</th><th>Direktversand</th></tr></thead>
		<tbody>${rows}</tbody></table></section>`;
	elements.body.querySelectorAll('input[readonly]').forEach(input=>input.onfocus=()=>input.select());
	const request = viewRequest;
	const perform = async send => {
		if (busy || request !== viewRequest || decisionPending) return;
		if (send) {
			decisionPending = true;
			try {
				const answer = await questions.askQuestion({title:'Persönliche Links versenden?',
					content:`${data.pending} einzelne E-Mails zur Runde «${roundView.round.title}» an die angezeigten SLUZ-Adressen senden?`,
					buttons:['Abbrechen','Links senden'],highlight:2,focus:1});
				if (answer.action !== 'button2' || request !== viewRequest || !document.getElementById('assessment-personal')) return;
			} finally { decisionPending = false; }
		}
		setBusy(true,send ? 'Einladungen werden verschickt …' : 'Liste wird kopiert …');
		try {
			const response = await invoke(send ? 'assessment:send-invitations' : 'assessment:copy-personal-links', {...args,revision:data.revision});
			if (!send) return showNotice('Namen und Links als JSON kopiert.', 'success');
			if (request === viewRequest) renderPersonalLinks(response.view,args);
			const {sent,failed,uncertain} = response.result;
			showNotice(`${sent} gesendet, ${failed} fehlgeschlagen, ${uncertain} unklar.`, failed || uncertain ? 'warning' : 'success');
		} catch (error) { showNotice(error.message, 'error'); }
		finally { if (request === viewRequest) setBusy(false); }
	};
	document.getElementById('personal-copy').onclick = () => perform(false);
	document.getElementById('personal-send').onclick = () => perform(true);
}

function openCreateDialog() {
	if (busy || roundView || !selectedClass || !overview || elements.createModal.style.display === 'flex') return;
	const bounds = deadlineBounds();
	elements.createForm.reset();
	elements.roundTitle.placeholder = `z. B. HS ${bounds.min.slice(0, 4)}`;
	elements.deadline.min = bounds.min;
	elements.deadline.max = bounds.max;
	document.getElementById('assessment-create-class').textContent = selectedClass;
	document.getElementById('assessment-deadline-hint').textContent =
		`Heute bis ${formatDate(bounds.max)} (höchstens 90 Tage). Ohne Datum gilt eine Frist von 30 Tagen.`;
	assessmentMotion.openDialog(elements.createModal);
	window.repetiererKristall?.refresh();
	elements.roundTitle.focus({preventScroll:true});
}

function closeCreateDialog() {
	if (busy) return;
	assessmentMotion.closeDialog(elements.createModal, () => {
		elements.createForm.reset();
		if (elements.addRound.checkVisibility()) elements.addRound.focus({preventScroll:true});
	});
}

async function createRound(event) {
	event.preventDefault();
	if (busy || !selectedClass || !elements.createModal.classList.contains('modal-open')) return;
	const title = elements.roundTitle.value.trim(), deadline = elements.deadline.value;
	if (!title) {
		showNotice('Bitte gib einen Titel für die Runde ein.', 'error');
		elements.roundTitle.focus();
		return;
	}
	try {
		if (elements.deadline.validity.badInput) throw new Error('Bitte gib ein gültiges Datum ein.');
		validateDeadline(deadline);
	} catch (error) {
		showNotice(error.message, 'error');
		elements.deadline.focus();
		return;
	}
	const request = ++viewRequest, className = selectedClass;
	setBusy(true, 'Runde wird erstellt …');
	try {
		const result = await invoke('assessment:create-round', {className, title, deadline});
		if (request !== viewRequest || elements.view.classList.contains('update-hidden')) return;
		overview = result;
		renderOverview(false);
		elements.body.scrollTop = 0;
	} catch (error) {
		if (request === viewRequest) showNotice(error.message, 'error');
		return;
	} finally {
		if (request === viewRequest) setBusy(false);
	}
	closeCreateDialog();
}

async function openRound(roundId) {
	if (busy) return;
 const request=++viewRequest,className=selectedClass;
	try {
		setBusy(true, 'Beurteilungsrunde wird geladen …', true);
		const result=await invoke('assessment:get-round', {className,roundId});
  if(request!==viewRequest || className!==selectedClass || elements.view.classList.contains('update-hidden'))return;
  roundView=result;
		await refreshBrevoState();
		if(request===viewRequest && !elements.view.classList.contains('update-hidden'))renderRound();
	} catch (error) {
		if(request===viewRequest)renderError(error.message);
	} finally {
		if(request===viewRequest)setBusy(false);
	}
}

function renderRound(background = false) {
 captureTeacherDraft();
	if (!background && assessmentMotion.beginPageChange(() => { renderRound(); })) return;
	const previousScroll=elements.body.scrollTop;
	elements.body.scrollTop = 0;
	const { round, summary, students, invitation, invitationError, deliveryValidation } = roundView;
	const assessmentConfigured = roundView.assessmentConfigured && !!round.cloudStatus;
	elements.heading.innerText = `${selectedClass} · ${round.title}`;
	toggle(elements.addRound, false);
	for (const message of [invitationError, summary.lastSyncResult?.invalid ? `${summary.lastSyncResult.invalid} ungültige Antworten wurden beim letzten Abruf ignoriert.` : '', summary.lastSyncResult?.ignoredRound ? `${summary.lastSyncResult.ignoredRound} Antworten aus einer anderen Runde wurden ignoriert.` : '']) {
		const signature = `${round.id}:${summary.lastSyncAt}:${message}`;
		if(!background && message && !roundNoticeSignatures.has(signature)) {roundNoticeSignatures.add(signature);showNotice(message,'warning');}
	}
	const syncLabel = summary.lastSyncAt ? `Zuletzt ${formatDateTime(summary.lastSyncAt)}` : 'Noch nicht synchronisiert';
	const studentRows = students.map(student => {
		const assessment = round.assessments[student.id] || {};
		return `<button type="button" class="assessment-student-row" data-teacher-index="${students.indexOf(student)}"><strong>${escapeHtml(student.name)}</strong><span>Selbst ${statusIcon(assessment.studentAnswers)}</span><span>Lehrer ${statusIcon(assessment.teacherAnswers)}</span><span>Versand ${mailIcon(assessment.mailStatus)}</span></button>`;
	}).join('');
	const unmatched = (round.unmatchedResponses || []).map(response => `
		<div class="assessment-match-row">
			<span><strong>${escapeHtml(response.name || 'Name fehlt')}</strong><small>${escapeHtml(response.email || 'E-Mail fehlt')}</small></span>
			<select data-match-response="${escapeAttribute(response.externalResponseId)}"><option value="">Schüler zuordnen …</option>${students.map(student => `<option value="${escapeAttribute(student.id)}">${escapeHtml(student.name)}</option>`).join('')}</select>
			<button class="btn-1" data-assign-response="${escapeAttribute(response.externalResponseId)}">Zuordnen</button>
		</div>`).join('');
	const duplicates = (round.duplicates || []).map(duplicate => `
		<div class="assessment-duplicate-row">
			<span><strong>${escapeHtml(duplicate.email)}</strong><small>${duplicate.count} Antworten</small></span>
			<select data-select-response>${duplicate.responses.map(response => `<option value="${escapeAttribute(response.externalResponseId)}"${response.externalResponseId === duplicate.selectedResponseId ? ' selected' : ''}>${escapeHtml(formatDateTime(response.timestamp))}</option>`).join('')}</select>
		</div>`).join('');
	const invalidHint = !deliveryValidation.valid ? `${deliveryValidation.incomplete.length} Schüler noch nicht versandbereit.` : !brevoState.configured ? brevoState.error||'E-Mail-Versand ist noch nicht eingerichtet.' : '';
	elements.body.innerHTML = `
		<div class="assessment-metrics">
			${metric('Selbstbeurteilungen', summary.selfCount, summary.studentCount)}
			${metric('Lehrerbeurteilungen', summary.teacherCount, summary.studentCount)}
			${metric('Versendet', summary.sentCount, summary.studentCount)}
			${metric('Synchronisation', summary.lastSyncStatus === 'failed' ? 'Fehler' : syncLabel, '')}
		</div>
		<div class="assessment-toolbar">
			<button class="btn-1${assessmentConfigured ? '' : ' disabled'}" id="assessment-sync-btn" title="${assessmentConfigured ? '' : 'Konfiguration für Mündliche Mitarbeit fehlt'}">Antworten aktualisieren</button>
			<button class="btn-2${invitation?.url ? '' : ' disabled'}" id="assessment-invitation-btn" ${invitation?.url ? '' : 'disabled'}>Einladungslink kopieren</button>
			${assessmentConfigured && round.cloudStatus === 'open' ? '<button type="button" class="btn-2" id="assessment-personal-btn">Persönliche Links</button>' : ''}
			<button class="btn-1" id="assessment-teacher-btn">Beurteilungen öffnen</button>
			<button class="btn-2${deliveryValidation.valid && brevoState.configured ? '' : ' disabled'}" id="assessment-send-btn" title="${escapeAttribute(invalidHint)}">Klassensatz versenden</button>
			${summary.failedCount ? '<button class="btn-2" id="assessment-retry-btn">Fehlgeschlagene erneut senden</button>' : ''}
		</div>
		${round.cloudStatus === 'open' ? '<button class="btn-2" id="assessment-close-round-btn">Runde schliessen</button>' : ''}
		${round.cloudStatus === 'closed' ? '<p class="assessment-warning">Runde geschlossen. Gespeicherte Antworten können weiterhin aktualisiert werden.</p>' : ''}
		${assessmentConfigured && ['closed','pending'].includes(round.cloudStatus) ? `<div class="assessment-reopen"><label>Neue Abgabefrist<input id="assessment-reopen-deadline" type="date" min="${deadlineBounds().min}" max="${deadlineBounds().max}" value="${zurichDate(Date.now()+7*DAY)}"></label><button class="btn-2" id="assessment-reopen-round-btn">${round.cloudStatus==='pending' ? 'Abgabefrist korrigieren und veröffentlichen' : 'Runde wieder öffnen'}</button><p>Der bestehende Umfragelink und bereits gespeicherte Antworten bleiben erhalten.</p></div>` : ''}
		${assessmentConfigured ? '<p class="assessment-auto-sync-note">Antworten werden automatisch alle 30 Sekunden synchronisiert.</p>' : ''}
		<details class="assessment-danger-zone"><summary>Weitere Aktionen</summary><button class="btn-danger" id="assessment-delete-round-btn">Runde lokal und online löschen</button></details>
		${!assessmentConfigured ? `<div class="assessment-warning">${!round.cloudStatus ? 'Diese Runde ist lokal archiviert. Gespeicherte Beurteilungen bleiben bearbeitbar. Für neue Online-Abgaben erstelle eine neue Runde.' : 'Die Online-Umfrage ist noch nicht verbunden. Importiere die Konfiguration für Mündliche Mitarbeit in den Einstellungen.'}</div>` : ''}
		${summary.duplicateCount ? `<section class="assessment-duplicates"><h3>Mehrfachantworten</h3><p class="assessment-warning">Standardmäßig wird die neueste Antwort verwendet. Hier kann eine frühere Abgabe gewählt werden.</p>${duplicates}</section>` : ''}
		${unmatched ? `<section class="assessment-unmatched"><h3>Manuelle Zuordnung erforderlich</h3>${unmatched}</section>` : ''}
		<section class="assessment-roster"><h3>Klassenübersicht</h3>${studentRows}</section>
		`;
	document.getElementById('assessment-personal-btn')?.addEventListener('click', () => openClassDetail(true));
	const sync = document.getElementById('assessment-sync-btn');
	if (sync && assessmentConfigured) sync.addEventListener('click', () => runRoundAction('assessment:sync-responses'));
	document.getElementById('assessment-teacher-btn').addEventListener('click', () => openTeacher(0));
 elements.body.querySelectorAll('[data-teacher-index]').forEach(button=>button.addEventListener('click',()=>openTeacher(Number(button.dataset.teacherIndex))));
	const invite = document.getElementById('assessment-invitation-btn');
	if (invite && invitation?.url) invite.addEventListener('click', async () => {
  try {await invoke('assessment:copy-invitation-link',{className:selectedClass,roundId:round.id});showNotice('Einladungslink kopiert.', 'success');}
  catch {showNotice('Der Einladungslink konnte nicht kopiert werden. Bitte erneut versuchen.','error');}
	});
	const send = document.getElementById('assessment-send-btn');
	if (!send.classList.contains('disabled')) send.addEventListener('click', () => openSendConfirm('pending'));
	const retry = document.getElementById('assessment-retry-btn');
	if (retry) retry.addEventListener('click', () => openSendConfirm('failed_only'));
	document.getElementById('assessment-delete-round-btn').addEventListener('click', openDeleteConfirm);
	document.getElementById('assessment-close-round-btn')?.addEventListener('click', () => runRoundAction('assessment:close-round'));
	document.getElementById('assessment-reopen-round-btn')?.addEventListener('click',()=>{
		const deadline=document.getElementById('assessment-reopen-deadline').value;
		try {validateDeadline(deadline,Date.now(),true);runRoundAction('assessment:reopen-round',{deadline});} catch(error){showNotice(error.message,'error');}
	});
	elements.body.querySelectorAll('[data-assign-response]').forEach(button => button.addEventListener('click', () => assignResponse(button.dataset.assignResponse)));
	elements.body.querySelectorAll('[data-select-response]').forEach(select => select.addEventListener('change', () => selectResponse(select.value)));
	if(background)elements.body.scrollTop=previousScroll;
}

async function runRoundAction(channel, extra = {}) {
	if(busy)return;
 const request=++viewRequest,className=selectedClass,roundId=roundView.round.id;
	try {
		setBusy(true, channel==='assessment:reopen-round' ? 'Runde wird geöffnet …' : 'Antworten werden aktualisiert …');
		const updated=await invoke(channel, {className,roundId,...extra});
  if(request!==viewRequest || className!==selectedClass || elements.view.classList.contains('update-hidden'))return;
  roundView=updated;
		renderRound();
		const result = roundView.summary.lastSyncResult;
		if(channel==='assessment:reopen-round')showNotice('Die Runde ist wieder geöffnet. Der bisherige Umfragelink bleibt gültig.','success');
		else if (channel==='assessment:sync-responses' && result) showNotice(result.added ? `${result.added} neue Antwort${result.added === 1 ? '' : 'en'} gespeichert.` : 'Keine neuen Antworten.', result.invalid ? 'warning' : 'success');
	} catch (error) {
		if(request===viewRequest)showNotice(error.message, 'error');
	} finally {
		if(request===viewRequest)setBusy(false);
	}
}

async function selectResponse(responseId) {
	try {
		roundView = await invoke('assessment:select-response', { className: selectedClass, roundId: roundView.round.id, responseId });
		renderRound();
		showNotice('Ausgewählte Antwort übernommen.', 'success');
	} catch (error) {
		showNotice(error.message, 'error');
	}
}

async function assignResponse(responseId) {
	const select = elements.body.querySelector(`[data-match-response="${cssEscape(responseId)}"]`);
	if (!select || !select.value) return showNotice('Bitte einen Schüler auswählen.', 'warning');
	try {
		roundView = await invoke('assessment:assign-response', { className: selectedClass, roundId: roundView.round.id, responseId, studentId: select.value });
		renderRound();
	} catch (error) {
		showNotice(error.message, 'error');
	}
}

function teacherParticipation(participation) {
	if (!participation || !(participation.visitedSessions || participation.absentSessions)) {
		return '<p id="teacher-participation">Noch keine zuordenbaren Sessiondaten.</p>';
	}
	const {visitedSessions, ratingCount, averagePoints, participationRate} = participation;
	const summary = [];
	if (!visitedSessions) summary.push('In allen Sessions abwesend');
	else summary.push(ratingCount === 1 ? '1 Beitrag' : `${ratingCount} Beiträge`);
	if (Number.isFinite(averagePoints)) summary.push(`Ø ${averagePoints.toLocaleString('de-CH', {maximumFractionDigits: 2})} ${averagePoints === 1 ? 'Punkt' : 'Punkte'}`);
	if (Number.isFinite(participationRate)) summary.push(`${Math.round(participationRate * 100)} % Beteiligung`);
	return `<details id="teacher-participation">
		<summary><span>Mitarbeit aus den Sessions</span><span>${escapeHtml(summary.join('  ·  '))}</span></summary>
		<div class="disclosure-content">${require('../src/studentDossierView').participationHtml(participation)}</div>
	</details>`;
}

function updateCommentAction(field) {
	const summary = field.closest('details').querySelector('summary');
	const hasComment = !!field.value.trim();
	if (summary.title && summary.classList.contains('has-comment') === hasComment) return;
	summary.classList.toggle('has-comment', hasComment);
	summary.title = hasComment ? 'Kommentar bearbeiten' : 'Kommentar hinzufügen';
	summary.querySelector('.sr-only').textContent = summary.title;
}

function openTeacher(index) {
	captureTeacherDraft();
	if (!roundView?.students.length) { renderEmpty('In dieser Klasse sind keine Schüler vorhanden.'); return; }
	if (assessmentMotion.beginPageChange(() => { openTeacher(index); })) return;
	elements.body.scrollTop = 0;
	teacherIndex = Math.max(0, Math.min(index, roundView.students.length - 1));
	const student = roundView.students[teacherIndex];
	const assessment = roundView.round.assessments[student.id] || {};
	const key = teacherKey(student), draft = teacherDrafts.get(key);
	const participation = roundView.participation?.find(row => row.studentId === student.sourceId);
	elements.heading.innerHTML = `${escapeHtml(student.name)} <span class="teacher-position">${teacherIndex + 1} / ${roundView.students.length}</span>`;
	const criteriaRows = roundView.round.criteria.map(criterion => {
		const self = assessment.studentAnswers && assessment.studentAnswers[criterion.id];
		const teacher = draft ? (draft.ratings[criterion.id]?.rated ? draft.ratings[criterion.id].value : undefined) : assessment.teacherAnswers?.[criterion.id];
		const rated = Number.isInteger(teacher) && teacher >= 1 && teacher <= 5;
		const inputId = `teacher-rating-${criterion.id}`;
		const comment = draft?.comments[criterion.id] ?? assessment.teacherCriterionComments?.[criterion.id] ?? '';
		return `<div class="teacher-criterion">
				<strong id="${escapeAttribute(inputId)}-label">${escapeHtml(criterion.label)}</strong>
				<span class="teacher-self">${escapeHtml(formatCriterionValue(criterion, self))}</span>
				<div class="teacher-rating${rated ? ' is-rated' : ''}">
					<input id="${escapeAttribute(inputId)}" type="range" min="1" max="5" step="1" value="${rated ? teacher : 3}" data-teacher-criterion="${escapeAttribute(criterion.id)}" data-rated="${rated}" aria-label="Lehrerbewertung: ${escapeAttribute(criterion.label)}" aria-valuetext="${rated ? escapeAttribute(formatCriterionValue(criterion, teacher)) : 'Noch nicht bewertet'}">
					<div class="teacher-rating-ticks" aria-hidden="true"><span>1</span><span>2</span><span>3</span><span>4</span><span>5</span></div>
					<output for="${escapeAttribute(inputId)}">${rated ? escapeHtml(formatCriterionValue(criterion, teacher)) : ''}</output>
				</div>
				<b class="teacher-difference" data-difference="${escapeAttribute(criterion.id)}">${self && rated ? signed(teacher - self) : '–'}</b>
				<details class="teacher-criterion-comment">
					<summary aria-describedby="${escapeAttribute(inputId)}-label">
						<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M7 4h10a4 4 0 0 1 4 4v6a4 4 0 0 1-4 4h-6l-6 4v-4.5A4 4 0 0 1 3 14V8a4 4 0 0 1 4-4Z"/><path d="M8 9h8m-8 4h5"/></svg>
						<span class="sr-only"></span>
					</summary>
					<textarea data-teacher-comment="${escapeAttribute(criterion.id)}" aria-label="Kommentar: ${escapeAttribute(criterion.label)}" placeholder="Kommentar zum Kriterium" rows="2" maxlength="2000">${escapeHtml(comment)}</textarea>
				</details>
		</div>`;
	}).join('');
	elements.body.innerHTML = `
		<section class="teacher-assessment">
			${teacherParticipation(participation)}
			<div class="teacher-grid-heading"><span>Kriterium</span><span>Selbstbeurteilung</span><span>Deine Bewertung</span><span>Differenz</span><span class="sr-only">Kommentar</span></div>
			${criteriaRows}
			<div class="teacher-comments">
				<div ${assessment.studentAdditionalQuality ? '' : 'hidden'}><h3>Zusätzliche Qualität</h3><p>${escapeHtml(assessment.studentAdditionalQuality)}</p></div>
				<div ${assessment.studentComment ? '' : 'hidden'}><h3>Sonstige Bemerkungen</h3><p>${escapeHtml(assessment.studentComment)}</p></div>
				<label for="teacher-comment">Dein Gesamtkommentar</label>
				<textarea id="teacher-comment" rows="3" maxlength="4000" placeholder="Optional">${escapeHtml(draft?.comment ?? assessment.teacherComment ?? '')}</textarea>
			</div>
			<div class="teacher-grade-summary">
				<label for="teacher-grade">Note</label>
				<input id="teacher-grade" type="text" inputmode="decimal" autocomplete="off" placeholder="1–6">
				<p id="teacher-grade-suggestion" aria-live="polite"></p>
				<button type="button" class="action-button action-inline" id="teacher-grade-reset">Vorschlag übernehmen</button>
				<details><summary>Wie wird die Note berechnet?</summary><p>Alle Kriterien zählen gleich. Negative Kriterien werden umgekehrt gewertet. Der Durchschnitt von 1–5 wird linear auf die Notenskala 1–6 übertragen und auf eine Dezimalstelle gerundet.</p></details>
			</div>
			<div class="teacher-actions">
				<button class="action-button action-secondary" id="teacher-previous-btn" ${teacherIndex === 0 ? 'disabled' : ''}>Vorheriger Schüler</button>
				<button class="action-button action-secondary" id="teacher-save-btn">Speichern</button>
				<button class="action-button action-primary" id="teacher-next-btn">Speichern &amp; ${teacherIndex + 1 < roundView.students.length ? 'weiter' : 'zur Übersicht'}</button>
			</div>
		</section>`;
	renderedTeacherKey = key;
	const gradeInput = document.getElementById('teacher-grade');
	gradeInput.dataset.manual = String(draft ? draft.manual : assessment.teacherGradeManual === true);
	gradeInput.value = draft?.grade ?? assessment.teacherGrade ?? '';
	gradeInput.addEventListener('input', () => { gradeInput.dataset.manual = 'true'; });
	document.getElementById('teacher-grade-reset').onclick = () => { gradeInput.dataset.manual = 'false'; updateGradeSuggestion(); };
	const details = elements.body.querySelector('details#teacher-participation');
	if (details) assessmentMotion.bindDisclosure(details);
	elements.body.querySelectorAll('[data-teacher-comment]').forEach(field => {
		updateCommentAction(field);
		field.addEventListener('input', () => updateCommentAction(field));
	});
	updateGradeSuggestion();
	elements.body.querySelectorAll('[data-teacher-criterion]').forEach(input => {
		const rate = () => {input.dataset.rated = 'true'; updateDifferences();updateGradeSuggestion();};
		input.addEventListener('input', rate);
		input.addEventListener('change', rate);
		// A click on the middle value must also count as an intentional rating.
		input.addEventListener('pointerup', rate);
		input.addEventListener('keydown', event => {
			if (event.key === 'Enter' || event.key === ' ') {event.preventDefault(); rate();}
		});
	});
	window.repetiererKristall?.refresh();
	document.getElementById('teacher-previous-btn').addEventListener('click', () => openTeacher(teacherIndex - 1));
	document.getElementById('teacher-save-btn').addEventListener('click', () => saveTeacher(false));
	document.getElementById('teacher-next-btn').addEventListener('click', () => saveTeacher(true));
}

function updateGradeSuggestion() {
	const answers = {};
	const sliders = elements.body.querySelectorAll('[data-teacher-criterion]');
	let completed = 0;
	for (const slider of sliders) {
		const rated = slider.dataset.rated === 'true';
		answers[slider.dataset.teacherCriterion] = rated ? Number(slider.value) : null;
		if (rated) completed++;
	}
	const progress = elements.header.querySelector('.teacher-progress progress');
	progress.max = sliders.length;
	progress.value = completed;
	progress.previousElementSibling.textContent = `${completed} von ${sliders.length} bewertet`;
	const grade = suggestedGrade(roundView.round.criteria, answers);
	const input = document.getElementById('teacher-grade');
	document.getElementById('teacher-grade-reset').disabled = grade === null;
	document.getElementById('teacher-grade-suggestion').textContent = grade === null ? 'Vorschlag nach vollständiger Bewertung.' : `Berechneter Vorschlag: ${grade.toFixed(1)}`;
	if (input.dataset.manual !== 'true') input.value = grade === null ? '' : grade.toFixed(1);
}

function formatCriterionValue(criterion, value) {
	const numeric = Number(value);
	if (!Number.isInteger(numeric) || numeric < 1 || numeric > 5) return '–';
	const label = Array.isArray(criterion.scaleLabels) ? criterion.scaleLabels[numeric - 1] : '';
	return label ? `${numeric} · ${label}` : String(numeric);
}

function updateDifferences() {
	const assessment = roundView.round.assessments[roundView.students[teacherIndex].id] || {};
	elements.body.querySelectorAll('[data-teacher-criterion]').forEach(input => {
		const id = input.dataset.teacherCriterion;
		const self = assessment.studentAnswers && assessment.studentAnswers[id];
		const criterion = roundView.round.criteria.find(item => item.id === id);
		const rated = input.dataset.rated === 'true';
		const rating = input.closest('.teacher-rating');
		rating.classList.toggle('is-rated', rated);
		const label = rated ? formatCriterionValue(criterion, input.value) : '';
		const output = rating.querySelector('output');
		if (output.textContent !== label) output.textContent = label;
		input.setAttribute('aria-valuetext', label || 'Noch nicht bewertet');
		elements.body.querySelector(`[data-difference="${cssEscape(id)}"]`).innerText = self && rated ? signed(Number(input.value) - self) : '–';
	});
}

async function saveTeacher(moveNext) {
 if(busy)return;
 const request=++viewRequest,className=selectedClass,roundId=roundView.round.id;
	const student = roundView.students[teacherIndex];
	const answers = {};
	const criterionComments = {};
	elements.body.querySelectorAll('[data-teacher-criterion]').forEach(input => { answers[input.dataset.teacherCriterion] = input.dataset.rated === 'true' ? Number(input.value) : 0; });
	elements.body.querySelectorAll('[data-teacher-comment]').forEach(field => { criterionComments[field.dataset.teacherComment] = field.value; });
	try {
  setBusy(true,'Lehrerbeurteilung wird gespeichert …');
		const updated = await invoke('assessment:save-teacher', { className: selectedClass, roundId: roundView.round.id, studentId: student.id, answers, criterionComments, grade: Number(document.getElementById('teacher-grade').value.trim().replace(',','.')), comment: document.getElementById('teacher-comment').value });
  if(request!==viewRequest || className!==selectedClass || roundView?.round.id!==roundId || elements.view.classList.contains('update-hidden'))return;
  teacherDrafts.delete(teacherKey(student));renderedTeacherKey=null;
		roundView = updated;
  showNotice('Lehrerbeurteilung gespeichert.','success');
		if (moveNext && teacherIndex < roundView.students.length - 1) openTeacher(teacherIndex + 1);
		else if(moveNext)renderRound();
  else openTeacher(teacherIndex);
	} catch (error) {
		if(request===viewRequest)showNotice(error.message, 'error');
	} finally {if(request===viewRequest)setBusy(false);}
}

const questions=require('./questions');
let decisionPending=false,deletingRound=false;
async function openSendConfirm(mode) {
 if(decisionPending||!roundView)return;
 decisionPending=true;
 const id=roundView.round.id, className=selectedClass;
 const count=mode==='failed_only'?roundView.summary.failedCount:roundView.summary.studentCount-roundView.summary.sentCount;
 try {
  const answer=await questions.askQuestion({title:'Resultate per E-Mail senden?',content:`${count} E-Mail${count===1?'':'s'} werden versendet. Erfolgreich versendete Resultate werden nicht erneut geschickt.`,buttons:['Nicht senden',`${count} E-Mail${count===1?'':'s'} senden`],highlight:2,focus:1});
  if(answer.action==='button2'&&roundView?.round.id===id&&selectedClass===className)await sendRound(mode);
 }finally{decisionPending=false;}
}
async function openDeleteConfirm() {
 if(decisionPending||!roundView)return;
 decisionPending=true;
 const id=roundView.round.id,className=selectedClass,sent=roundView.summary.sentCount;
 try {
  const answer=await questions.askQuestion({title:'Beurteilungsrunde löschen?',content:`Die Antworten und Bewertungen von „${roundView.round.title}“ werden gelöscht.${sent?` Auch die lokalen Versanddaten von ${sent} Resultaten gehen verloren.`:''}`,buttons:['Runde behalten','Runde löschen'],highlight:1,focus:1,destructive:2});
  if(answer.action==='button2'&&roundView?.round.id===id&&selectedClass===className)await deleteRound();
 }finally{decisionPending=false;}
}

async function deleteRound() {
	if(deletingRound)return;
	try {
		deletingRound=true;
		overview = await invoke('assessment:delete-round', { className: selectedClass, roundId: roundView.round.id });
		roundView = null;
		renderOverview();
		showNotice('Beurteilungsrunde gelöscht.', 'success');
	} catch (error) {
		showNotice(error.message, 'error');
	} finally {
		deletingRound=false;
	}
}

async function sendRound(mode) {
	try {
		setBusy(true, 'Persönliche Auswertungen werden versendet …');
		const payload = await invoke('assessment:send-round', { className: selectedClass, roundId: roundView.round.id, mode });
		roundView = payload.round;
		renderRound();
		showNotice(`${payload.result.sent} erfolgreich versendet, ${payload.result.failed} fehlgeschlagen.`, payload.result.failed ? 'warning' : 'success');
	} catch (error) {
		showNotice(error.message, 'error');
	} finally {
		setBusy(false);
	}
}

async function loadIntegrationStatuses() {
	const request=++integrationRequest;
	try {
		const [assessment, brevo] = await Promise.all([invoke('assessment:config-status'), invoke('assessment:brevo-status')]);
		const connection=assessment.connection;
		if(request!==integrationRequest)return;
		brevoState = brevo;
		elements.assessmentConfigStatus.innerText = assessment.configured ? 'Umfrage: Eingerichtet' : assessment.invalid ? assessment.error : 'Umfrage: Nicht eingerichtet';
		elements.assessmentApiStatus.innerText = !assessment.configured?'API: Nicht eingerichtet':!connection?'API: Wird automatisch geprüft …':connection.error?`API: ${connection.error}`:connection.fallback?'API: Erreichbar über akzuwo.ch (Fallback)':'API: Erreichbar';
		toggle(elements.assessmentConfigRemove, assessment.configured);
		elements.assessmentConfigImport.innerText = assessment.configured ? 'Konfiguration ersetzen' : 'Konfiguration importieren';
		elements.brevoStatus.innerText = brevo.configured ? brevo.mode==='cloud'?`Cloudversand · ${brevo.remaining} von 200 Mails heute verfügbar · gemeinsames Limit (UTC)`:`Lokaler SMTP-Versand · Tageslimit ${brevo.dailyLimit||200}` : brevo.invalid ? brevo.error : 'Lokaler SMTP-Versand ist nicht eingerichtet';
		const localLimit=document.getElementById('smtp-mail-limit-setting');localLimit.disabled=brevo.mode==='cloud'||!!brevo.invalid;
		const showSmtp=brevo.mode!=='cloud'&&!brevo.invalid;
		document.getElementById('smtp-mail-limit-row').classList.toggle('update-hidden',!showSmtp);
		document.getElementById('smtp-settings-actions').classList.toggle('update-hidden',!showSmtp);
		toggle(elements.brevoRemove, brevo.localConfigured??brevo.configured);
		elements.brevoRemove.innerText='Lokale SMTP-Daten entfernen';
		elements.brevoImport.innerText = brevo.localConfigured ? 'Lokale Konfiguration ersetzen' : 'Konfiguration importieren';
	} catch (error) {
		if(request!==integrationRequest)return;
		setIntegrationMessage(elements.brevoStatus, error.message, 'error');
	}
}

async function refreshBrevoState() {
	try { brevoState = await invoke('assessment:brevo-status'); } catch (error) { brevoState = { configured: false }; }
}

async function integrationAction(channel, target, done) {
	try {
		const result = await invoke(channel);
		if (result && result.cancelled) return;
		await done(result);
	} catch (error) {
		setIntegrationMessage(target, error.message, 'error');
	}
}

async function invoke(channel, args) {
	const response = await ipcRenderer.invoke(channel, args || {});
	if (!response || !response.ok) {
		const error = new Error(response && response.error && response.error.message || 'Die Aktion konnte nicht abgeschlossen werden.');
		error.code = response && response.error && response.error.code;
		error.incomplete = response && response.error && response.error.incomplete;
		throw error;
	}
	return response.data;
}

function setBusy(active, message, replaceContent = false, layout = 'assessment') {
	busy = active;
	elements.body.classList.toggle('assessment-busy', active);
	elements.body.classList.toggle('assessment-loading-content', active && replaceContent);
	elements.body.setAttribute('aria-busy', String(active));
	elements.body.inert = active && !replaceContent;
	elements.addRound.disabled = active;
	if (replaceContent) {
		toggle(elements.addRound, false);
		elements.body.scrollTop = 0;
	}
	if (elements.createModal.classList.contains('modal-open')) {
		elements.createForm.setAttribute('aria-busy', String(active));
		elements.roundTitle.readOnly = elements.deadline.readOnly = active;
		elements.createCancel.disabled = elements.createButton.disabled = active;
		elements.createButton.textContent = active ? 'Wird erstellt …' : 'Erstellen';
		elements.roundTitle.focus({preventScroll:true});
	}
	elements.back.disabled = active;
	elements.operationStatus.textContent = active && !replaceContent ? message || 'Wird geladen …' : '';
	elements.operationStatus.classList.toggle('update-hidden', !active || replaceContent);
	if (active && replaceContent) elements.body.replaceChildren(window.createRepetiererLoadingState(message, layout));
}

function renderEmpty(message) {
	elements.heading.innerText = 'Beurteilungsrunden';
	toggle(elements.addRound, false);
	elements.body.innerHTML = `<p class="assessment-empty">${escapeHtml(message)}</p>`;
}

function renderError(message) {
	showNotice(message, 'error');
	elements.body.innerHTML = `<p class="assessment-empty">Die Ansicht konnte nicht geladen werden.</p><div><button class="btn-2" id="assessment-retry-btn">Erneut laden</button></div>`;
	document.getElementById('assessment-retry-btn').addEventListener('click', loadOverview);
}

function showNotice(message, type = 'info') {
	return notify[type](message,{title:'Mündliche Mitarbeit'});
}

function metric(label, value, total) {
	return `<div class="assessment-metric"><span>${escapeHtml(label)}</span><strong>${escapeHtml(value)}${total !== '' ? ` <small>/ ${escapeHtml(total)}</small>` : ''}</strong></div>`;
}

function setIntegrationMessage(element, message, type) {
	notify[type](message,{title:'Integrationen'});
}

function toggle(element, visible) {
	element.classList.toggle('update-hidden', !visible);
}

function statusIcon(value) { return value ? '<b class="status-done">✓</b>' : '<b class="status-open">○</b>'; }
function mailIcon(status) { return status === 'sent' ? '<b class="status-done">✓</b>' : status === 'failed' ? '<b class="status-error">!</b>' : '<b class="status-open">○</b>'; }
function signed(value) { return value > 0 ? `+${value}` : String(value); }
function formatDate(value) { const [year, month, day] = String(value).split('-'); return `${day}.${month}.${year}`; }
function formatDateTime(value) { const date = new Date(value); return Number.isNaN(date.getTime()) ? 'unbekannt' : date.toLocaleString('de-CH', { dateStyle: 'short', timeStyle: 'short' }); }
function escapeHtml(value) { return String(value === undefined || value === null ? '' : value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;'); }
function escapeAttribute(value) { return escapeHtml(value).replace(/`/g, '&#96;'); }
function cssEscape(value) { return window.CSS && CSS.escape ? CSS.escape(value) : String(value).replace(/["\\]/g, '\\$&'); }

module.exports = { invoke };
ipcRenderer.on('assessment:health-changed',()=>void loadIntegrationStatuses());
// Read the main process's startup result; subsequent health checks push updates.
void loadIntegrationStatuses();
