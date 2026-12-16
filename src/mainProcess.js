const { ipcMain, app, BrowserWindow, dialog, clipboard } = require('electron');
const fs = require('fs');
const path = require('path');
const os = require('os');
require('./documentation').registerDocumentation({app,ipcMain,dialog,BrowserWindow});
const { getBackupPreview, getAppSettings, getPendingExcelEntries, getExcelFilePath, saveExcelFilePath, saveAppSettings, clearWiggersRulePenalties, addBackupEntry, addPendingExcelEntry, removePendingExcelEntries, removeBackupEntries, logEvent, getLogs, getPaths, getLastShownUpdateVersion, saveLastShownUpdateVersion } = require('./storage.js');
const { readReleaseNotesForVersion, stripReleaseNotesHeader } = require('./releaseNotes.js');
const { ANALYTICS_ENDPOINT, ANALYTICS_APP_ID, getAnalyticsApiKey } = require('./analyticsConfig.js');
const { registerAssessmentHandlers } = require('./assessment/mainAssessment.js');
const { createTeachingSessionStore } = require('./teachingSessions.js');
const { participationEntry } = require('./participationHistory');
const { createOllamaService } = require('./ai/ollamaService.js');
const {createAiIntegration} = require('./ai/integration');
const { createAiToolRegistry } = require('./ai/toolRegistry.js');
const { createAiAssistantService } = require('./ai/assistantService.js');
const isDebugMode = require('./debugFlags').isDebugMode(process.argv);
const sessionEntries = [];
let lastUndoEntry;
let lastRedoEntry;
let programModule;
let ExcelJSModule;
let teachingSessionStore;
let repetitionSaving=false;
let restoringBackup=false;
const sessionFinish=require('./sessionFinish').createSessionFinish({
 getSession:()=>getTeachingSessionStore().getActiveSession(),getSelection:()=>getProgram().getSelectedPerson(),isSaving:()=>repetitionSaving||homeworkBusy||restoringBackup,
 endSession:id=>getTeachingSessionStore().endSession(id),
 onEnded:session=>{getProgram().cancelRepetitionTiming();getProgram().setAbsences([],()=>{});logEvent('Unterrichts-Session beendet',{sessionId:session.id,className:session.className});}
});
ipcMain.handle('session:finish-status',()=>sessionFinish.snapshot());
ipcMain.handle('session:finish',(event,args)=>{
 const result=sessionFinish.finish(args);
 if(result.success)event.sender.send('teaching-session-ended');
 return result;
});
const ollamaService = createAiIntegration({service:createOllamaService(),getEnabled:()=>getAppSettings().aiIntegrationEnabled,setEnabled:enabled=>require('./storage').setAiIntegrationEnabled(enabled)});
const aiAssistants = new WeakMap();
const MAX_REPORT_COMMENT_LENGTH = 4000;
const MAX_REPORT_LOG_LENGTH = 200000;

function getProgram() {
	if (!programModule) programModule = require('./program.js');
	return programModule;
}

function createWorkbook() {
	if (!ExcelJSModule) ExcelJSModule = require('exceljs');
	return new ExcelJSModule.Workbook();
}

function getTeachingSessionStore() {
	if (!teachingSessionStore) teachingSessionStore = createTeachingSessionStore(getPaths().teachingSessionsPath);
	return teachingSessionStore;
}

function getAiAssistant(sender) {
	const existing = aiAssistants.get(sender);
	if (existing) return existing;
	let uiContext = {};
	const assistant = createAiAssistantService({
		ollama: ollamaService,
		onActivity: activity => sender.send('ai-activity', activity),
		makeRegistry: () => createAiToolRegistry({
			program: getProgram(), sessions: getTeachingSessionStore(),
			getUiContext: () => uiContext,
			notifyNavigation: command => sender.send('ai-navigate', command),
			notifyWrite: (type, session) => {
			if (type === 'participation') {
				logEvent('Mitarbeit per lokaler KI erfasst', { sessionId: session.id });
				participationSaved(sender, session);
			}
			},
			commitGrade: (classId, studentId, grade) => new Promise((resolve, reject) => {
				if(repetitionSaving||homeworkBusy||restoringBackup)return reject(new Error('Eine Änderung wird bereits gespeichert.'));
				repetitionSaving=true;
				try{
				const selected = getProgram().selectSpecificPerson(studentId);
				if (!selected){repetitionSaving=false;return reject(new Error('Person kann nicht für eine Repetition ausgewählt werden.'));}
				const selectionToken=getProgram().getSelectedPerson()?.selectionToken,sessionId=getTeachingSessionStore().getActiveSession()?.id;
				getProgram().saveGrade(grade, (error, entry) => {
					try{
					if (error || !entry) return reject(new Error('Repetitionsnote konnte nicht gespeichert werden.'));
					const saved = handleExcelBackupEntry({ sender }, entry);
					if (!saved) return reject(new Error('Repetitionsnote konnte nicht gespeichert werden.'));
					recordActiveSessionRepetition(entry);
					getProgram().cancelRepetitionTiming();
					sender.send('finished', undefined);
					sender.send('repetition-saved', {type:'grade',sessionId,selectionToken,excelWriteSucceeded:entry.excelWriteSucceeded});
					resolve({ saved: true, pendingExcel: !entry.excelWriteSucceeded, classId, studentId, grade });
					}catch(error){reject(error);}finally{repetitionSaving=false;}
				});
				}catch(error){repetitionSaving=false;reject(error);}
			})
		})
	});
	const holder = { assistant, setContext: value => { uiContext = sanitizeAiContext(value); } };
	aiAssistants.set(sender, holder);
	return holder;
}

function sanitizeAiContext(value) {
	if (!value || typeof value !== 'object') return {};
	return {
		page: ['repetition', 'participation', 'evaluation', 'statistics', 'student'].includes(value.page) ? value.page : 'repetition',
		classId: typeof value.classId === 'string' ? value.classId.slice(0, 80) : null,
		studentId: Number.isInteger(value.studentId) ? value.studentId : null,
		sessionId: typeof value.sessionId === 'string' ? value.sessionId.slice(0, 100) : null
	};
}

ipcMain.handle('ai:status', () => ollamaService.status());
ipcMain.handle('ai:setup', async (event,payload) => {
	if(payload?.confirmed!==true)return {state:'cancelled',message:'Die Einrichtung wurde nicht bestätigt.'};
	try { return await ollamaService.setup(progress => event.sender.send('ai-setup-progress', progress)); }
	catch (error) { return { state: 'error', message: error.message }; }
});
ipcMain.handle('ai:remove', event => {
	const result=ollamaService.remove();
	aiAssistants.get(event.sender)?.assistant.reset();
	for(const window of BrowserWindow.getAllWindows())window.webContents.send('ai-integration-changed',result);
	return result;
});
ipcMain.handle('ai:ask', async (event, payload) => {
	ollamaService.requireEnabled();
	const holder = getAiAssistant(event.sender);
	holder.setContext(payload && payload.context);
	const result=await holder.assistant.ask(payload && payload.text);
	ollamaService.requireEnabled();
	return result;
});
ipcMain.handle('ai:confirm', (event, payload) => {ollamaService.requireEnabled();return getAiAssistant(event.sender).assistant.decide(payload && payload.token, !!(payload && payload.approved));});
ipcMain.handle('ai:reset', event => { getAiAssistant(event.sender).assistant.reset(); return { ok: true }; });

logEvent('App gestartet', { version: app.getVersion() });

/*
 * events
 */

// minimize
ipcMain.on('minimize', (event, args) => {
	BrowserWindow.getFocusedWindow().minimize();
});

// quit
ipcMain.on('quit', (event, args) => {
	app.quit();
});

ipcMain.handle('copy-log-text',async(_event,text)=>{
 if(typeof text!=='string' || text.length>1000000)throw new Error('Ungueltiger Logtext.');
 await clipboard.writeText(text);return {copied:true};
});

// app version
ipcMain.on('get-version', (event, args) => {
	let metadata={version:app.getVersion()};
	try {
		metadata={...JSON.parse(fs.readFileSync(path.join(app.getAppPath(), 'package.json'), 'utf8')),version:app.getVersion()};
	} catch (error) {
		// Die Versionsnummer bleibt auch ohne optionale lokale Build-Metadaten verfügbar.
	}
	event.sender.send('version',app.getVersion(),require('./buildInfo').getBuildInfo(metadata));
});

ipcMain.on('get-update-news', (event, args) => {
	const version = app.getVersion();
	if (getLastShownUpdateVersion() === version) return;

	const section = readReleaseNotesForVersion(app.getAppPath(), version);
	const notes = stripReleaseNotesHeader(section);
	if (!notes) return;

	event.sender.send('update-news-data', {
		version: version,
		notes: notes
	});
});

ipcMain.on('update-news-dismissed', (event, version) => {
	const currentVersion = app.getVersion();
	if (version && version !== currentVersion) return;
	saveLastShownUpdateVersion(currentVersion);
	logEvent('Update-News angezeigt', { version: currentVersion });
});

ipcMain.on('get-debug-mode', (event, args) => {
	event.sender.send('debug-mode', isDebugMode);
});

// settings
ipcMain.handle('local-api:copy-access',()=>{
 const tokenFile=path.join(getPaths().storageDir,'local-api-token');
 clipboard.writeText(`http://127.0.0.1:17839/v1\n${tokenFile}`);return {copied:true};
});
ipcMain.on('get-settings', (event,args) => {
 const program=getProgram(),filePath=program.getCurrentFilePath(),classes=program.getClasses()||[];
 const active=getTeachingSessionStore().getActiveSession();
 const sameFile=!active?.filePath || require('./storage').getFileIdentifier(active.filePath)===require('./storage').getFileIdentifier(filePath);
 const defaultClass=sameFile && classes.includes(active?.className)?active.className:'';
 const className=typeof args?.className==='string'?(classes.includes(args.className)?args.className:''):defaultClass;
 event.sender.send('settings-data',require('./storage').getClassSettings(filePath,className),getPaths(),program.getExtraJokerMigrationStatus(className),{filePath,className,classes});
});
ipcMain.on('get-ui-settings', event=>event.sender.send('ui-settings',getProgram().getCurrentSettings()));
ipcMain.on('save-settings', (event,settings) => {
 const program=getProgram();
 const details={live:settings?.live===true,requestId:settings?.requestId};
 try {
 if(settings?.scope==='combined') {
  const filePath=program.getCurrentFilePath(),className=settings.className||'';
  if((className && (!(program.getClasses()||[]).includes(className)||filePath!==settings.filePath)) || (!className && settings.filePath && settings.filePath!==filePath)) {
   event.sender.send('settings-save-failed','Die geladene Datei oder Klasse hat sich geändert. Bitte die Einstellungen erneut öffnen.',details);return;
  }
  require('./storage').saveScopedSettings(settings,filePath,className);
 } else saveAppSettings(settings||{});
 if(Object.hasOwn(settings||{},'localApiEnabled'))require('./localApi/lifecycle').reconcile({app,profile:getPaths().storageDir,enabled:require('./storage').getAppSettings().localApiEnabled,launch:app.isPackaged});
 if(Object.hasOwn(settings||{},'wiggersRuleEnabled'))program.clearWiggersRulePenalties();
 if(!details.live)logEvent('Einstellungen gespeichert');event.sender.send('settings-saved',program.getCurrentSettings(),details);
 } catch {event.sender.send('settings-save-failed','Die Einstellungen konnten nicht gespeichert werden. Bitte die Schreibrechte des App-Profils prüfen.',details);}
});

// file
ipcMain.on('file', (event, args) => {
	let file = dialog.showOpenDialogSync(BrowserWindow.getFocusedWindow(), {
		properties: ['openFile'],
		filters: [{ name: 'Excel Dateien (*.xlsx)', extensions: ['xlsx'] }]
	});
	if (file) {
		saveExcelFilePath(file[0]);
		logEvent('Datei ausgewählt', { filePath: file[0] });
		getProgram().setFile(file[0], result => {
			logEvent(result ? 'Excel eingelesen' : 'Fehler beim Lesen', { filePath: file[0] });
			sendClassesOrJokerMigration(event, result, file[0]);
		});
	}
});

// load the last selected file automatically
ipcMain.on('load-saved-file', (event, args) => {
	const filePath = getExcelFilePath();
	if (!filePath || !fs.existsSync(filePath)) {
		event.sender.send('saved-file-missing', filePath);
		return;
	}

	getProgram().setFile(filePath, result => {
		logEvent(result ? 'Excel eingelesen' : 'Fehler beim Lesen', { filePath: filePath, automatic: true });
		sendClassesOrJokerMigration(event, result, filePath);
		event.sender.send('pending-excel-status', getPendingExcelEntries().length);
	});
});

// class
ipcMain.on('class', (event, args) => {
	getProgram().setClass(args, result => {
		event.sender.send('ui-settings',getProgram().getCurrentSettings());
		event.sender.send('ready', result);
	});
});

// start
ipcMain.on('start', (event, args) => {
	if (!getTeachingSessionStore().getActiveSession()) {
		event.sender.send('teaching-session-required');
		return;
	}
	const selectedPerson = getProgram().selectPerson();
	if (selectedPerson) {
		event.sender.send('name', selectedPerson, getSelectionNames(), getProgram().getSelectedPerson());
	} else {
		event.sender.send('no-person-available');
	}
});


ipcMain.on('get-session-setup', event => {
	const className = getProgram().getCurrentClass();
	event.sender.send('session-setup-data', {
		className: className || '',
		persons: className ? getProgram().getClassPersons(className) : []
	});
});

ipcMain.on('get-active-teaching-session', event => {
	event.sender.send('active-teaching-session-data', getTeachingSessionStore().getActiveSession());
});

ipcMain.on('resume-teaching-session', event => {
	const active = getTeachingSessionStore().getActiveSession();
	if (!active || getProgram().getCurrentClass() !== active.className) {
		event.sender.send('active-teaching-session-data', active);
		return;
	}
	getProgram().setAbsences((active.absentStudents || []).map(person => person.id), () => {
		event.sender.send('active-teaching-session-data', active);
	});
});

ipcMain.on('start-teaching-session', (event, args) => {
	const className = getProgram().getCurrentClass();
	const persons = className ? getProgram().getClassPersons(className) : [];
	if (!className || !args || args.className !== className) {
		event.sender.send('teaching-session-start-failed', { reason: 'no-class-selected' });
		return;
	}
	const absentIds = Array.isArray(args.absentIds) ? args.absentIds : [];
	getProgram().setAbsences(absentIds, absenceResult => {
		if (!absenceResult || !absenceResult.success) {
			event.sender.send('teaching-session-start-failed', absenceResult || { reason: 'absence-save-failed' });
			return;
		}
		const result = getTeachingSessionStore().startSession(className, persons, absentIds,getProgram().getCurrentFilePath());
		if (result.success) {
			logEvent('Unterrichts-Session gestartet', { sessionId: result.session.id, className, present: result.session.presentStudents.length, absent: result.session.absentStudents.length });
			event.sender.send('teaching-session-started', result.session);
		} else {
			event.sender.send('teaching-session-start-failed', result);
		}
	});
});

ipcMain.on('end-teaching-session', (event, sessionId) => {
 const result=sessionFinish.finish({sessionId});
 event.sender.send(result.success?'teaching-session-ended':'teaching-session-end-failed',result);
});

ipcMain.on('add-participation-entry', (event, args) => {
	const active = getTeachingSessionStore().getActiveSession();
	if (!active || !args || args.sessionId !== active.id) {
		event.sender.send('participation-entry-failed', { reason: 'no-active-session' });
		return;
	}
	const result = getTeachingSessionStore().addParticipation(active.id, args.studentId, args.points);
	if (result.success) {
		logEvent('Mitarbeit erfasst', { sessionId: active.id, studentId: args.studentId, points: args.points });
		participationSaved(event.sender, result.session);
	} else {
		event.sender.send('participation-entry-failed', result);
	}
});

ipcMain.on('get-participation-summary', (event, className) => {
	event.sender.send('participation-summary-data', getTeachingSessionStore().getParticipationSummary(className || ''));
});

// get persons list for manual selection
ipcMain.on('get-persons', (event, args) => {
	const persons = getProgram().getPersons();
	event.sender.send('persons-list', persons);
});

ipcMain.on('get-editor-persons', (event, args) => {
	const program = getProgram();
	const className = args?.className || program.getCurrentClass();
	const meta = {className, requestId:args?.requestId, filePath:program.getCurrentFilePath()};
	if (!meta.filePath || !(program.getClasses() || []).includes(className)) {
		event.sender.send('editor-persons-load-failed', {reason:'no-class-selected'}, meta); return;
	}
	event.sender.send('editor-persons-data', program.getClassPersons(className), meta);
});

ipcMain.on('get-class-statistics', (event, args) => {
	try {event.sender.send('class-statistics-data',getProgram().getClassStatistics());}
	catch(error){require('./notifications').error('Die Statistik konnte nicht gelesen werden. '+error.message,{title:'Statistik',target:event.sender});event.sender.send('class-statistics-data',[]);}
});

ipcMain.on('get-absence-persons', (event, args) => {
	event.sender.send('absence-persons-data', getProgram().getAbsencePersons());
});

ipcMain.on('save-absences', (event, absentIds) => {
	getProgram().setAbsences(absentIds, result => {
		if (result && result.success) {
			logEvent('Abwesenheiten gespeichert', { count: result.count });
			event.sender.send('absences-saved', result);
		} else {
			event.sender.send('absences-save-failed', result || { success: false, reason: 'unknown' });
		}
	});
});

ipcMain.on('save-editor-persons', (event, editorPersons, args) => {
	const program = getProgram(), className = args?.className || program.getCurrentClass();
	const meta = {className, requestId:args?.requestId, filePath:program.getCurrentFilePath()};
	if (args?.filePath && args.filePath !== meta.filePath) {event.sender.send('editor-persons-save-failed', {reason:'stale-file'}, meta); return;}
	program.saveEditorPersons(editorPersons, result => {
		if (result && result.success) {
			logEvent('Excel Personen bearbeitet', { count: editorPersons ? editorPersons.length : 0 });
			event.sender.send('editor-persons-saved', {...result, persons:program.getClassPersons(className)}, meta);
		} else {
			logEvent('Excel Personen bearbeiten fehlgeschlagen', result || {});
			event.sender.send('editor-persons-save-failed', result || { success: false, reason: 'unknown' }, meta);
		}
	}, className);
});

// get probability list
ipcMain.on('get-probabilities', (event, args) => {
	event.sender.send('probability-data', getProgram().getProbabilities());
});

ipcMain.on('get-undo-status', (event, args) => {
	event.sender.send('undo-status', getUndoStatus());
	event.sender.send('redo-status', getRedoStatus());
});

ipcMain.on('undo-last-action', (event, args) => {
	if (args === 'participation' && lastUndoEntry?.type !== 'participation') return;
	undoLastAction(event);
});

ipcMain.on('redo-last-action', (event, args) => {
	if (args === 'participation' && lastRedoEntry?.type !== 'participation') return;
	redoLastAction(event);
});

ipcMain.on('export-session-protocol', (event, format) => {
	exportSessionProtocol(event, format);
});

ipcMain.on('import-class-list', (event, args) => {
	importClassList(event);
});

ipcMain.on('confirm-class-list-import', (event, args) => {
	confirmClassListImport(event, args || {});
});

// select specific person
ipcMain.on('select-person', (event, personId) => {
	const result = getProgram().selectSpecificPerson(personId);
	if (result) {
		event.sender.send('name', result, getSelectionNames(), getProgram().getSelectedPerson());
	}
});

function getSelectionNames() {
	return getProgram().getPersons().map(person => person.name).filter(Boolean);
}

registerAssessmentHandlers({ getProgram, getPaths });

let homeworkBusy=false;
ipcMain.handle('homework:status',()=>{
 try{return getProgram().getHomeworkStatus();}catch(error){return {error:error.message};}
});
ipcMain.handle('homework:prepare',async(_event,fingerprint)=>{
 if(homeworkBusy||repetitionSaving||restoringBackup)return {success:false,error:'Bitte warte, bis die laufende Aktion abgeschlossen ist.'};
 if(!getProgram().getCurrentSettings().homeworkEnabled)return {success:false,error:'Hausaufgaben sind deaktiviert.'};
 homeworkBusy=true;
 try{return await new Promise(resolve=>getProgram().migrateHomework(fingerprint,resolve));}finally{homeworkBusy=false;}
});
ipcMain.handle('homework:persons',()=>{
 try{return {success:true,persons:getProgram().getHomeworkPersons()};}catch(error){return {success:false,error:error.message};}
});
ipcMain.handle('homework:save',async(event,args)=>{
 const session=getTeachingSessionStore().getActiveSession();
 const identify=require('./storage').getFileIdentifier;
 if(session?.filePath && identify(session.filePath)!==identify(getProgram().getCurrentFilePath()))return {success:false,error:'Die Session gehört zu einer anderen Exceldatei. Bitte die Session beenden und für diese Datei neu starten.'};
 if(homeworkBusy || repetitionSaving || restoringBackup || !session || session.id!==args?.sessionId || session.className!==getProgram().getCurrentClass() || !session.presentStudents.some(p=>p.id===args.personId) || !getProgram().getCurrentSettings().homeworkEnabled)return {success:false,error:'Bitte eine anwesende Person in der aktiven Session auswählen.'};
 homeworkBusy=true;
 try {
  return await new Promise(resolve=>getProgram().saveHomework(args.personId,args.grade,entry=>{
   if(!entry)return resolve({success:false,error:'Ungültige Note oder Person.'});
   const accepted=handleExcelBackupEntry(event,entry);
   if(accepted)getTeachingSessionStore().addHomework(session.id,entry);
   resolve({success:accepted,entry,error:entry.excelWriteError});
  }));
 } catch(error){return {success:false,error:error.message};}finally{homeworkBusy=false;}
});

// ok
ipcMain.on('repetition-timing-start', (_event, token) => { getProgram().startRepetitionTiming(token); });
ipcMain.on('repetition-timing-cancel', () => { getProgram().cancelRepetitionTiming(); });
ipcMain.on('ok', (event, args) => {
 if(repetitionSaving||homeworkBusy||restoringBackup)return;
 const selection=getProgram().getSelectedPerson(),sessionId=getTeachingSessionStore().getActiveSession()?.id;
 if(!selection?.selectionToken||!Number.isFinite(args)||args<1||args>6){event.sender.send('finished','invalid-grade');return;}
 repetitionSaving=true;
 const failed=()=>{repetitionSaving=false;event.sender.send('finished','save-failed');};
 try{getProgram().saveGrade(args, (result, backupEntry) => {
  try{
   if(result||!handleExcelBackupEntry(event,backupEntry)){failed();return;}
   recordActiveSessionRepetition(backupEntry);getProgram().cancelRepetitionTiming();repetitionSaving=false;
   event.sender.send('finished');
   event.sender.send('repetition-saved',{type:'grade',sessionId,selectionToken:selection.selectionToken,excelWriteSucceeded:backupEntry.excelWriteSucceeded});
  }catch{failed();}
 });}catch{failed();}
});

// joker
ipcMain.on('joker', (event, args) => {
 if(repetitionSaving||homeworkBusy||restoringBackup||!getProgram().getSelectedPerson()?.selectionToken)return;
 repetitionSaving=true;
 try{getProgram().setJoker((result,backupEntry)=>{
  try{
   const saved=!result&&handleExcelBackupEntry(event,backupEntry);
   if(saved){recordActiveSessionRepetition(backupEntry);getProgram().cancelRepetitionTiming();}
   event.sender.send('finished',saved?undefined:'save-failed');
   if(saved)event.sender.send('repetition-saved',{type:'joker',excelWriteSucceeded:backupEntry.excelWriteSucceeded});
  }catch{event.sender.send('finished','save-failed');}finally{repetitionSaving=false;}
 });}catch{repetitionSaving=false;event.sender.send('finished','save-failed');}
});

function recordActiveSessionRepetition(entry) {
	const active = getTeachingSessionStore().getActiveSession();
	if (active) getTeachingSessionStore().addRepetition(active.id, entry);
}

// backup
ipcMain.on('get-backup', (event, args) => {
	logEvent('Backup geöffnet');
	const preview = getBackupPreview(undefined, getTeachingSessionStore().readData().sessions);
	event.sender.send('backup-data', { ...preview, currentFile: getProgram().getCurrentFilePath() }, getPaths());
});

function participationSaved(sender, session) {
	const entry = participationEntry(session, session.participationEntries.at(-1));
	sessionEntries.push(entry);
	lastUndoEntry = entry;
	lastRedoEntry = null;
	sender.send('participation-entry-saved', session);
	sendHistoryStatus(sender);
}

function sendHistoryStatus(sender) {
	sender.send('undo-status', getUndoStatus());
	sender.send('redo-status', getRedoStatus());
}

function changeParticipation(sender, entry, undone, individual = false) {
	if (restoringBackup || entry?.type !== 'participation') throw new Error('Öffne das Backup erneut.');
	const identify = require('./storage').getFileIdentifier;
	if (entry.filePath && identify(entry.filePath) !== identify(getProgram().getCurrentFilePath())) {
		throw new Error('Öffne zuerst die Excel-Datei dieses Eintrags.');
	}
	getTeachingSessionStore().changeParticipation(entry, undone);
	if (undone) {
		removeSessionEntry(entry.id);
		if (lastUndoEntry?.id === entry.id) lastUndoEntry = sessionEntries.at(-1);
		lastRedoEntry = entry;
	} else {
		sessionEntries.push(entry);
		lastUndoEntry = entry;
		lastRedoEntry = null;
	}
	logEvent(undone ? 'Mitarbeit rückgängig gemacht' : 'Mitarbeit wiederhergestellt', { sessionId: entry.sessionId });
	sender.send('participation-history-changed', getTeachingSessionStore().getActiveSession());
	if (!individual) sender.send(undone ? 'undo-completed' : 'redo-completed', { success: true, entry });
	sendHistoryStatus(sender);
}

ipcMain.handle('backup:undo-participation', (event, item) => {
	try {
		// The session store checks every field against the original before moving the entry.
		changeParticipation(event.sender, item, true, true);
		return { success: true };
	} catch (error) { return backupProblem(error); }
});

function backupProblem(error) {
	const message = error.code || error instanceof SyntaxError
		? 'Prüfe den Zugriff auf die Excel-Datei, den Backup-Ordner und den freien Speicherplatz.'
		: error.message;
	return { success: false, error: message };
}

ipcMain.handle('backup:preview', (_event, id) => {
	try {
		return { success: true, ...require('./backupRestore').preview(id) };
	} catch (error) { return backupProblem(error); }
});

ipcMain.handle('backup:restore', async (event, request) => {
	const { id, version } = request || {};
	if (restoringBackup || repetitionSaving || homeworkBusy) {
		return { success: false, error: 'Warte, bis die laufende Änderung gespeichert ist.' };
	}
	restoringBackup = true;
	try {
		const { safetyCopy, removedIds } = await require('./backupRestore').restore(id, version);
		const program = getProgram(), file = program.getCurrentFilePath();
		const removed = new Set(removedIds);
		for (let i = sessionEntries.length - 1; i >= 0; i--) {
			if (removed.has(sessionEntries[i].id)) sessionEntries.splice(i, 1);
		}
		lastUndoEntry = sessionEntries.findLast(entry => entry.id === id);
		lastRedoEntry = null;
		logEvent('Backup wiederhergestellt', { id, count: removed.size, backupPath: safetyCopy });
		if (safetyCopy) sendClassesOrJokerMigration(event, program.getClasses(), file);
		event.sender.send('participation-history-changed', getTeachingSessionStore().getActiveSession());
		sendHistoryStatus(event.sender);
		event.sender.send('pending-excel-status', getPendingExcelEntries().length);
		return { success: true, safetyCopy: safetyCopy && path.basename(safetyCopy) };
	} catch (error) {
		logEvent('Backup nicht wiederhergestellt', { code: error.code });
		return backupProblem(error);
	} finally { restoringBackup = false; }
});

ipcMain.on('get-logs', (event, args) => {
	logEvent('Log geöffnet');
	event.sender.send('log-data', getLogs(), getPaths());
});

ipcMain.on('get-report-preview', (event, args) => {
	if (!require('./featureFlags').problemReportsEnabled) return;
	event.sender.send('report-preview-data', buildReportPayload(''));
});

ipcMain.on('send-problem-report', async (event, args) => {
	if (!require('./featureFlags').problemReportsEnabled) {
		event.sender.send('problem-report-result', {ok:false, error:'feature-disabled'});
		return;
	}
	const comment = args && typeof args.comment === 'string' ? args.comment : '';
	const payload = buildReportPayload(comment.slice(0, MAX_REPORT_COMMENT_LENGTH));
	const headers = {
		'Content-Type': 'application/json',
		'X-App-Id': ANALYTICS_APP_ID
	};
	const analyticsApiKey = getAnalyticsApiKey(app.getPath('userData'));
	if (analyticsApiKey) headers['X-Analytics-Key'] = analyticsApiKey;

	try {
		const response = await fetch(ANALYTICS_ENDPOINT, {
			method: 'POST',
			headers: headers,
			body: JSON.stringify(payload)
		});
		const responseText = await response.text();
		let responseBody = {};
		try {
			responseBody = responseText ? JSON.parse(responseText) : {};
		} catch (error) {
			responseBody = {};
		}

		if (!response.ok || !responseBody.ok) {
			const errorCode = responseBody && responseBody.error ? responseBody.error : `http_${response.status}`;
			logEvent('Fehlerbericht konnte nicht gesendet werden', { error: errorCode, status: response.status });
			event.sender.send('problem-report-result', {
				ok: false,
				error: errorCode
			});
			return;
		}

		logEvent('Fehlerbericht gesendet', { requestId: responseBody.requestId, storagePath: responseBody.storagePath });
		event.sender.send('problem-report-result', {
			ok: true,
			id: responseBody.requestId || '',
			storedAs: responseBody.storagePath || ''
		});
	} catch (error) {
		logEvent('Fehlerbericht konnte nicht gesendet werden', { error: getErrorMessage(error) });
		event.sender.send('problem-report-result', {
			ok: false,
			error: 'network_error'
		});
	}
});

// pending excel entries
ipcMain.on('get-pending-excel-status', (event, args) => {
	event.sender.send('pending-excel-status', getPendingExcelEntries().length);
});

ipcMain.on('flush-pending-excel', (event, args) => {
	const pendingEntries = getPendingExcelEntries();
	if (pendingEntries.length === 0) {
		event.sender.send('pending-excel-status', 0);
		return;
	}

	getProgram().applyPendingExcelEntries(pendingEntries, result => {
		if (result && result.success) {
			const appliedBackupIds=require('./storage').markPendingExcelApplied(result.applied||[]);
			for(const entry of sessionEntries)if(appliedBackupIds.has(entry.id)){entry.excelWriteSucceeded=true;delete entry.excelWriteReason;delete entry.pendingEntryId;}
			event.sender.send('undo-status',getUndoStatus());
			logEvent('Excel aktualisiert', { applied: result.applied || [] });
		} else {
			logEvent(result && result.reason === 'excel-locked' ? 'Konflikt erkannt' : 'Fehler beim Schreiben', result || {});
		}

		const remaining = getPendingExcelEntries().length;
		event.sender.send('pending-excel-status', remaining);
		event.sender.send('pending-excel-flushed', Object.assign({}, result, { remaining: remaining }));
	});
});

ipcMain.on('reload-excel', (event, args) => {
	const pendingEntries = getPendingExcelEntries();
	if (pendingEntries.length > 0) {
		logEvent('Konflikt erkannt', { action: 'reload-excel', pendingEntries: pendingEntries.length });
		event.sender.send('reload-excel-conflict', pendingEntries.length);
		return;
	}

	reloadExcelFile(event);
});

ipcMain.on('reload-excel-force', (event, args) => {
	logEvent('Excel neu laden trotz lokaler Änderungen bestätigt');
	reloadExcelFile(event);
});

ipcMain.on('discard-pending-excel-entry', (event, pendingEntryId) => {
	removePendingExcelEntries([pendingEntryId]);
	event.sender.send('pending-excel-status', getPendingExcelEntries().length);
});

ipcMain.on('run-joker-migration', (event, args) => {
	logEvent('Joker-Migration gestartet');
	getProgram().migrateJokers(result => {
		if (result && result.success) {
			logEvent('Joker-Migration abgeschlossen', { migratedCells: result.migratedCells });
			event.sender.send('joker-migration-done', result);
			sendClassesOrJokerMigration(event, result.worksheets, getExcelFilePath());
		} else {
			logEvent('Joker-Migration fehlgeschlagen', result || {});
			event.sender.send('joker-migration-failed', result || { success: false, reason: 'unknown' });
		}
	});
});

ipcMain.on('run-joker-date-migration', (event, fingerprint) => {
 getProgram().migrateJokerDates(fingerprint, result => {
  event.sender.send('joker-date-migration-result',result);
  if(result.success) event.sender.send('classes',result.worksheets,getProgram().getCurrentFilePath());
 });
});
ipcMain.on('skip-joker-date-migration', event => {
 event.sender.send('classes',getProgram().getClasses(),getProgram().getCurrentFilePath());
});

ipcMain.on('run-extra-joker-migration', (event, args) => {
	const className=args?.className||getProgram().getCurrentClass();
	if(!className || !(getProgram().getClasses()||[]).includes(className) || (args?.filePath && args.filePath!==getProgram().getCurrentFilePath())) {event.sender.send('extra-joker-migration-failed',{reason:'no-class-selected'});return;}
	logEvent('Extra-Joker-Migration gestartet', { filePath: getProgram().getCurrentFilePath() });
	getProgram().migrateExtraJokersAfterThree(result => {
		if (result && result.success) {
			logEvent('Extra-Joker-Migration abgeschlossen', {
				updatedPersons: result.updatedPersons || 0,
				filePath: getProgram().getCurrentFilePath()
			});
			event.sender.send('extra-joker-migration-done', result);
			return;
		}

		logEvent('Extra-Joker-Migration nicht durchgefuehrt', result || {});
		event.sender.send('extra-joker-migration-failed', result || { success: false, reason: 'unknown' });
	},className);
});

ipcMain.on('cancel-joker-migration', (event, args) => {
	logEvent('Joker-Migration abgebrochen');
});

function handleExcelBackupEntry(event, backupEntry) {
	if (!backupEntry) return false;
	const storedBackupEntry = addBackupEntry(backupEntry);
	let pendingEntry;
	logEvent('Backup erstellt', {
		type: storedBackupEntry.type,
		personName: storedBackupEntry.personName,
		excelWriteSucceeded: storedBackupEntry.excelWriteSucceeded,
		reason: storedBackupEntry.excelWriteReason
	});

	if (!storedBackupEntry.excelWriteSucceeded && ['excel-write-failed', 'excel-locked'].includes(storedBackupEntry.excelWriteReason)) {
		pendingEntry = addPendingExcelEntry(storedBackupEntry);
		logEvent(storedBackupEntry.excelWriteReason === 'excel-locked' ? 'Konflikt erkannt' : 'Fehler beim Schreiben', {
			type: storedBackupEntry.type,
			personName: storedBackupEntry.personName,
			reason: storedBackupEntry.excelWriteReason
		});
		event.sender.send('excel-write-pending', pendingEntry);
	}

	if (storedBackupEntry.excelWriteSucceeded || pendingEntry) {
		const undoEntry = Object.assign({}, storedBackupEntry, {
			pendingEntryId: pendingEntry && pendingEntry.id
		});
		sessionEntries.push(undoEntry);
		lastUndoEntry = undoEntry;
		lastRedoEntry = null;
	}

	event.sender.send('pending-excel-status', getPendingExcelEntries().length);
	event.sender.send('undo-status', getUndoStatus());
	event.sender.send('redo-status', getRedoStatus());
	return !!(storedBackupEntry.excelWriteSucceeded || pendingEntry);
}

function getUndoStatus() {
	return {
		available: !!lastUndoEntry,
		entry: lastUndoEntry ? {
			type: lastUndoEntry.type,
			points: lastUndoEntry.points,
			personName: lastUndoEntry.personName,
			grade: lastUndoEntry.grade,
			excelWriteSucceeded: lastUndoEntry.excelWriteSucceeded
		} : null
	};
}

function getRedoStatus() {
	return {
		available: !!lastRedoEntry,
		entry: lastRedoEntry ? {
			type: lastRedoEntry.type,
			points: lastRedoEntry.points,
			personName: lastRedoEntry.personName,
			grade: lastRedoEntry.grade,
			excelWriteSucceeded: lastRedoEntry.excelWriteSucceeded
		} : null
	};
}

function undoLastAction(event) {
	if (!lastUndoEntry) {
		event.sender.send('undo-failed', { success: false, reason: 'nothing-to-undo' });
		return;
	}

	const entry = lastUndoEntry;
	if (entry.type === 'participation') {
		try { changeParticipation(event.sender, entry, true); }
		catch (error) { event.sender.send('undo-failed', backupProblem(error)); }
		return;
	}
	if (!entry.excelWriteSucceeded) {
		removePendingExcelEntries([entry.pendingEntryId].filter(Boolean));
		removeBackupEntries([entry.id]);
		getProgram().deactivateWiggersRuleForEntry(entry);
		removeSessionEntry(entry.id);
		lastUndoEntry = sessionEntries[sessionEntries.length - 1];
		lastRedoEntry = entry;
		logEvent('Letzte Aktion rückgängig gemacht', { type: entry.type, personName: entry.personName, pendingOnly: true });
		event.sender.send('pending-excel-status', getPendingExcelEntries().length);
		getTeachingSessionStore().setEntryUndone(entry,true);
		event.sender.send('undo-completed', { success: true, entry: entry, pendingOnly: true });
		event.sender.send('undo-status', getUndoStatus());
		event.sender.send('redo-status', getRedoStatus());
		return;
	}

	getProgram().undoLastExcelEntry(entry, result => {
		if (result && result.success) {
			removeBackupEntries([entry.id]);
			removeSessionEntry(entry.id);
			lastUndoEntry = sessionEntries[sessionEntries.length - 1];
			lastRedoEntry = entry;
			logEvent('Letzte Aktion rückgängig gemacht', { type: entry.type, personName: entry.personName });
			getTeachingSessionStore().setEntryUndone(entry,true);
		event.sender.send('undo-completed', { success: true, entry: entry });
			event.sender.send('undo-status', getUndoStatus());
			event.sender.send('redo-status', getRedoStatus());
			return;
		}

		logEvent('Rückgängig fehlgeschlagen', result || {});
		event.sender.send('undo-failed', result || { success: false, reason: 'unknown' });
		event.sender.send('undo-status', getUndoStatus());
		event.sender.send('redo-status', getRedoStatus());
	});
}

function redoLastAction(event) {
	if (!lastRedoEntry) {
		event.sender.send('redo-failed', { success: false, reason: 'nothing-to-redo' });
		return;
	}

	const entry = Object.assign({}, lastRedoEntry);
	if (entry.type === 'participation') {
		try { changeParticipation(event.sender, entry, false); }
		catch (error) { event.sender.send('redo-failed', backupProblem(error)); }
		return;
	}
	if (!entry.excelWriteSucceeded) {
		const storedBackupEntry = addBackupEntry(Object.assign({}, entry, {
			excelWriteSucceeded: false,
			excelWriteReason: entry.excelWriteReason || 'redo-pending'
		}));
		const pendingEntry = addPendingExcelEntry(storedBackupEntry);
		const sessionEntry = Object.assign({}, storedBackupEntry, {
			pendingEntryId: pendingEntry.id
		});
		sessionEntries.push(sessionEntry);
		lastUndoEntry = sessionEntry;
		lastRedoEntry = null;
		getProgram().activateWiggersRuleForEntry(sessionEntry);
		logEvent('Letzte Aktion erneut angewendet', { type: entry.type, personName: entry.personName, pendingOnly: true });
		event.sender.send('pending-excel-status', getPendingExcelEntries().length);
		getTeachingSessionStore().setEntryUndone(entry,false);
		event.sender.send('redo-completed', { success: true, entry: sessionEntry, pendingOnly: true });
		event.sender.send('undo-status', getUndoStatus());
		event.sender.send('redo-status', getRedoStatus());
		return;
	}

	getProgram().redoExcelEntry(entry, result => {
		if (result && result.success && (!result.applied || result.applied.length > 0)) {
			const storedBackupEntry = addBackupEntry(Object.assign({}, entry, {
				excelWriteSucceeded: true,
				excelWriteError: undefined,
				excelWriteReason: undefined
			}));
			sessionEntries.push(storedBackupEntry);
			lastUndoEntry = storedBackupEntry;
			lastRedoEntry = null;
			logEvent('Letzte Aktion erneut angewendet', { type: entry.type, personName: entry.personName });
			getTeachingSessionStore().setEntryUndone(entry,false);
		event.sender.send('redo-completed', { success: true, entry: storedBackupEntry });
			event.sender.send('undo-status', getUndoStatus());
			event.sender.send('redo-status', getRedoStatus());
			return;
		}

		if (result && ['excel-locked', 'excel-write-failed'].includes(result.reason)) {
			const storedBackupEntry = addBackupEntry(Object.assign({}, entry, {
				excelWriteSucceeded: false,
				excelWriteError: result.error,
				excelWriteReason: result.reason
			}));
			const pendingEntry = addPendingExcelEntry(storedBackupEntry);
			const sessionEntry = Object.assign({}, storedBackupEntry, {
				pendingEntryId: pendingEntry.id
			});
			sessionEntries.push(sessionEntry);
			lastUndoEntry = sessionEntry;
			lastRedoEntry = null;
			getProgram().activateWiggersRuleForEntry(sessionEntry);
			logEvent('Redo als Pending gespeichert', { type: entry.type, personName: entry.personName, reason: result.reason });
			event.sender.send('excel-write-pending', pendingEntry);
			event.sender.send('pending-excel-status', getPendingExcelEntries().length);
			getTeachingSessionStore().setEntryUndone(entry,false);
		event.sender.send('redo-completed', { success: true, entry: sessionEntry, pendingOnly: true });
			event.sender.send('undo-status', getUndoStatus());
			event.sender.send('redo-status', getRedoStatus());
			return;
		}

		logEvent('Redo fehlgeschlagen', result || {});
		event.sender.send('redo-failed', result || { success: false, reason: 'unknown' });
		event.sender.send('undo-status', getUndoStatus());
		event.sender.send('redo-status', getRedoStatus());
	});
}

function removeSessionEntry(id) {
	const index = sessionEntries.findIndex(entry => entry.id === id);
	if (index >= 0) sessionEntries.splice(index, 1);
}

async function exportSessionProtocol(event, format) {
	const normalizedFormat = format === 'pdf' ? 'pdf' : format === 'both' ? 'both' : 'csv';
	if (sessionEntries.length === 0) {
		event.sender.send('session-protocol-empty');
		return;
	}

	if (normalizedFormat === 'both') {
		const folderPaths = dialog.showOpenDialogSync(BrowserWindow.getFocusedWindow(), {
			title: 'Sitzungsprotokoll exportieren',
			properties: ['openDirectory', 'createDirectory']
		});
		if (!folderPaths || folderPaths.length === 0) return;

		const basePath = path.join(folderPaths[0], `Repetierer-Sitzungsprotokoll-${getIsoDate()}`);
		const csvPath = `${basePath}.csv`;
		const pdfPath = `${basePath}.pdf`;
		try {
			fs.writeFileSync(csvPath, buildProtocolCsv(sessionEntries), 'utf8');
			await writeProtocolPdf(pdfPath);
			logEvent('Sitzungsprotokoll exportiert', { format: 'both', filePaths: [pdfPath, csvPath], count: sessionEntries.length });
			event.sender.send('session-protocol-exported', { success: true, filePaths: [pdfPath, csvPath], format: 'both' });
		} catch (error) {
			logEvent('Sitzungsprotokoll Export fehlgeschlagen', { format: 'both', error: getErrorMessage(error) });
			event.sender.send('session-protocol-export-failed', { success: false, reason: 'combined-write-failed', error: getErrorMessage(error) });
		}
		return;
	}

	const extension = normalizedFormat === 'pdf' ? 'pdf' : 'csv';
	const filePath = dialog.showSaveDialogSync(BrowserWindow.getFocusedWindow(), {
		title: 'Sitzungsprotokoll exportieren',
		defaultPath: `Repetierer-Sitzungsprotokoll-${getIsoDate()}.${extension}`,
		filters: [{ name: extension.toUpperCase(), extensions: [extension] }]
	});
	if (!filePath) return;

	if (normalizedFormat === 'pdf') {
		writeProtocolPdf(filePath)
			.then(() => {
				logEvent('Sitzungsprotokoll exportiert', { format: 'pdf', filePath: filePath, count: sessionEntries.length });
				event.sender.send('session-protocol-exported', { success: true, filePath: filePath, format: 'pdf' });
			})
			.catch(error => {
				logEvent('Sitzungsprotokoll Export fehlgeschlagen', { format: 'pdf', error: getErrorMessage(error) });
				event.sender.send('session-protocol-export-failed', { success: false, reason: 'pdf-write-failed', error: getErrorMessage(error) });
			});
		return;
	}

	try {
		fs.writeFileSync(filePath, buildProtocolCsv(sessionEntries), 'utf8');
		logEvent('Sitzungsprotokoll exportiert', { format: 'csv', filePath: filePath, count: sessionEntries.length });
		event.sender.send('session-protocol-exported', { success: true, filePath: filePath, format: 'csv' });
	} catch (error) {
		logEvent('Sitzungsprotokoll Export fehlgeschlagen', { format: 'csv', error: getErrorMessage(error) });
		event.sender.send('session-protocol-export-failed', { success: false, reason: 'csv-write-failed', error: getErrorMessage(error) });
	}
}

function protocolValues(entry) {
	if (entry.type === 'participation') return ['Mündliche Mitarbeit', entry.points, 'Session gespeichert'];
	const action = entry.type === 'joker' ? 'Joker' : entry.type === 'homework' ? 'Hausaufgaben' : 'Note';
	return [action, entry.grade ?? '', entry.excelWriteSucceeded ? 'Excel gespeichert' : 'Excel offen'];
}

function buildProtocolCsv(entries) {
	const rows = [
		['Zeitpunkt', 'Datum', 'Klasse', 'Person', 'Aktion', 'Note / Punkte', 'Status', 'Datei']
	].concat(entries.map(entry => [
		formatDateTime(entry.createdAt),
		entry.date || '',
		entry.className || '',
		entry.personName || '',
		...protocolValues(entry),
		entry.filePath || ''
	]));

	return `\ufeff${rows.map(row => row.map(csvCell).join(';')).join('\n')}`;
}

function csvCell(value) {
	const text = String(value === null || value === undefined ? '' : value);
	return `"${text.replace(/"/g, '""')}"`;
}

function writeProtocolPdf(filePath) {
	const html = buildProtocolHtml(sessionEntries);
	const pdfWindow = new BrowserWindow({
		show: false,
		webPreferences: {
			nodeIntegration: false,
			contextIsolation: true
		}
	});

	return pdfWindow.loadURL(`data:text/html;charset=utf-8,${encodeURIComponent(html)}`)
		.then(() => pdfWindow.webContents.printToPDF({ printBackground: true, pageSize: 'A4' }))
		.then(data => {
			fs.writeFileSync(filePath, data);
			pdfWindow.close();
		})
		.catch(error => {
			if (!pdfWindow.isDestroyed()) pdfWindow.close();
			throw error;
		});
}

function buildProtocolHtml(entries) {
	const rows = entries.map(entry => `
		<tr>
			<td>${escapeHtml(formatDateTime(entry.createdAt))}</td>
			<td>${escapeHtml(entry.date || '')}</td>
			<td>${escapeHtml(entry.className || '')}</td>
			<td>${escapeHtml(entry.personName || '')}</td>
			${protocolValues(entry).map(value => `<td>${escapeHtml(value)}</td>`).join('')}
		</tr>
	`).join('');

	return `<!doctype html>
	<html lang="de">
	<head>
		<meta charset="utf-8">
		<style>
			body { color: #202125; font-family: Arial, sans-serif; margin: 32px; }
			h1 { font-size: 24px; margin: 0 0 8px; }
			p { color: #555; margin: 0 0 20px; }
			table { border-collapse: collapse; width: 100%; }
			th, td { border: 1px solid #d9d9d9; font-size: 11px; padding: 8px; text-align: left; }
			th { background: #2563eb; color: white; font-weight: 700; }
			tr:nth-child(even) td { background: #f5f7f7; }
		</style>
	</head>
	<body>
		<h1>Repetierer Sitzungsprotokoll</h1>
		<p>Exportiert am ${escapeHtml(formatDateTime(new Date().toISOString()))}</p>
		<table>
			<thead>
				<tr>
					<th>Zeitpunkt</th>
					<th>Datum</th>
					<th>Klasse</th>
					<th>Person</th>
					<th>Aktion</th>
					<th>Note / Punkte</th>
					<th>Status</th>
				</tr>
			</thead>
			<tbody>${rows}</tbody>
		</table>
	</body>
	</html>`;
}

function importClassList(event) {
	const targetPath = getExcelFilePath();
	if (!targetPath) {
		event.sender.send('class-list-import-failed', { success: false, reason: 'no-target-file' });
		return;
	}
	if (getPendingExcelEntries().length > 0) {
		event.sender.send('class-list-import-failed', { success: false, reason: 'pending-changes' });
		return;
	}

	const selectedFiles = dialog.showOpenDialogSync(BrowserWindow.getFocusedWindow(), {
		title: 'Klassenliste importieren',
		properties: ['openFile'],
		filters: [
			{ name: 'Excel/CSV', extensions: ['xlsx', 'csv'] },
			{ name: 'Excel Dateien (*.xlsx)', extensions: ['xlsx'] },
			{ name: 'CSV Dateien (*.csv)', extensions: ['csv'] }
		]
	});
	if (!selectedFiles || selectedFiles.length === 0) return;

	const sourcePath = selectedFiles[0];
	readClassListImportData(sourcePath)
		.then(importData => {
			const normalizedNames = normalizeImportedNames(importData.names);
			const uniqueNames = normalizedNames.slice(0, 25);
			if (uniqueNames.length === 0) {
				event.sender.send('class-list-import-failed', { success: false, reason: 'no-names-found' });
				return;
			}

			event.sender.send('class-list-import-preview', {
				success: true,
				sourcePath: sourcePath,
				targetPath: targetPath,
				detectedClassName: sanitizeWorksheetName(importData.className || path.basename(sourcePath, path.extname(sourcePath))),
				names: uniqueNames,
				count: uniqueNames.length,
				truncated: normalizedNames.length > uniqueNames.length
			});
		})
		.catch(error => {
			logEvent('Klassenliste Import fehlgeschlagen', { error: getErrorMessage(error), sourcePath: sourcePath });
			event.sender.send('class-list-import-failed', { success: false, reason: 'import-failed', error: getErrorMessage(error) });
		});
}

function confirmClassListImport(event, args) {
	const sourcePath = args.sourcePath;
	const targetPath = getExcelFilePath();
	const className = sanitizeWorksheetName(args.className || '');
	if (!targetPath) {
		event.sender.send('class-list-import-failed', { success: false, reason: 'no-target-file' });
		return;
	}
	if (getPendingExcelEntries().length > 0) {
		event.sender.send('class-list-import-failed', { success: false, reason: 'pending-changes' });
		return;
	}
	if (!sourcePath || !className) {
		event.sender.send('class-list-import-failed', { success: false, reason: 'missing-class-name' });
		return;
	}

	readClassListImportData(sourcePath)
		.then(importData => {
			const normalizedNames = normalizeImportedNames(importData.names);
			const uniqueNames = normalizedNames.slice(0, 25);
			if (uniqueNames.length === 0) {
				event.sender.send('class-list-import-failed', { success: false, reason: 'no-names-found' });
				return;
			}

			return appendImportedClassToWorkbook(targetPath, className, uniqueNames)
				.then(() => {
					saveExcelFilePath(targetPath);
					logEvent('Klassenliste importiert', { sourcePath: sourcePath, targetPath: targetPath, className: className, count: uniqueNames.length });
					getProgram().setFile(targetPath, worksheets => {
						sendClassesOrJokerMigration(event, worksheets, targetPath);
						event.sender.send('class-list-imported', {
							success: true,
							sourcePath: sourcePath,
							targetPath: targetPath,
							className: className,
							count: uniqueNames.length,
							truncated: normalizedNames.length > uniqueNames.length
						});
					});
				});
		})
		.catch(error => {
			const reason = error && error.code ? error.code : 'import-failed';
			logEvent('Klassenliste Import fehlgeschlagen', { error: getErrorMessage(error), sourcePath: sourcePath, targetPath: targetPath });
			event.sender.send('class-list-import-failed', { success: false, reason: reason, error: getErrorMessage(error) });
		});
}

function readClassListImportData(filePath) {
	if (path.extname(filePath).toLowerCase() === '.csv') {
		return Promise.resolve(extractImportDataFromRows(fs.readFileSync(filePath, 'utf8').split(/\r?\n/).map(line => parseCsvLine(line))));
	}

	const workbook = createWorkbook();
	return workbook.xlsx.readFile(filePath).then(() => extractImportDataFromWorksheet(workbook.worksheets[0]));
}

function extractNamesFromCsv(content) {
	const rows = content.split(/\r?\n/).map(line => parseCsvLine(line));
	return extractBestTextColumn(rows);
}

function parseCsvLine(line) {
	const cells = [];
	let current = '';
	let quoted = false;
	for (let i = 0; i < line.length; i++) {
		const char = line[i];
		const next = line[i + 1];
		if (char === '"' && quoted && next === '"') {
			current += '"';
			i++;
		} else if (char === '"') {
			quoted = !quoted;
		} else if ((char === ';' || char === ',') && !quoted) {
			cells.push(current);
			current = '';
		} else {
			current += char;
		}
	}
	cells.push(current);
	return cells;
}

function extractNamesFromWorksheet(worksheet) {
	if (!worksheet) return [];
	const rows = [];
	worksheet.eachRow({ includeEmpty: false }, row => {
		rows.push(row.values.slice(1).map(value => getPlainCellValue(value)));
	});
	return extractBestTextColumn(rows);
}

function extractImportDataFromWorksheet(worksheet) {
	if (!worksheet) return { names: [], className: '' };
	const rows = [];
	worksheet.eachRow({ includeEmpty: false }, row => {
		rows.push(row.values.slice(1).map(value => getPlainCellValue(value)));
	});
	return extractImportDataFromRows(rows);
}

function extractImportDataFromRows(rows) {
	const headerData = extractSchulnetzRows(rows);
	if (headerData.names.length > 0) return headerData;
	return { names: extractBestTextColumn(rows), className: '' };
}

function extractSchulnetzRows(rows) {
	for (let rowIndex = 0; rowIndex < rows.length; rowIndex++) {
		const headers = rows[rowIndex].map(value => normalizeHeader(value));
		const lastNameColumn = headers.indexOf('nachname');
		const firstNameColumn = headers.indexOf('vorname');
		const classColumn = headers.indexOf('klasse');
		if (lastNameColumn < 0 || firstNameColumn < 0) continue;

		const names = [];
		const classCounts = new Map();
		for (let i = rowIndex + 1; i < rows.length; i++) {
			const firstName = String(rows[i][firstNameColumn] || '').trim();
			const lastName = String(rows[i][lastNameColumn] || '').trim();
			if (!firstName && !lastName) continue;
			names.push(`${firstName} ${lastName}`.trim());

			if (classColumn >= 0) {
				const className = String(rows[i][classColumn] || '').trim();
				if (className) classCounts.set(className, (classCounts.get(className) || 0) + 1);
			}
		}

		return {
			names: names,
			className: getMostCommonValue(classCounts)
		};
	}
	return { names: [], className: '' };
}

function normalizeHeader(value) {
	return String(value || '').trim().toLowerCase().replace(/ü/g, 'ue').replace(/ä/g, 'ae').replace(/ö/g, 'oe');
}

function getMostCommonValue(counts) {
	let bestValue = '';
	let bestCount = 0;
	counts.forEach((count, value) => {
		if (count > bestCount) {
			bestValue = value;
			bestCount = count;
		}
	});
	return bestValue;
}

function extractBestTextColumn(rows) {
	const maxColumns = rows.reduce((max, row) => Math.max(max, row.length), 0);
	let bestNames = [];
	for (let column = 0; column < maxColumns; column++) {
		const names = rows.map(row => row[column]).filter(Boolean);
		if (names.length > bestNames.length) bestNames = names;
	}
	return bestNames;
}

function normalizeImportedNames(names) {
	const seen = new Set();
	return (names || [])
		.map(name => String(name || '').trim())
		.filter(name => name && !isLikelyNameHeader(name))
		.filter(name => {
			const key = name.toLowerCase();
			if (seen.has(key)) return false;
			seen.add(key);
			return true;
		});
}

function isLikelyNameHeader(value) {
	return ['name', 'namen', 'schüler', 'schueler', 'student', 'students', 'person', 'klasse'].includes(String(value).trim().toLowerCase());
}

function getPlainCellValue(value) {
	if (value === null || value === undefined) return '';
	if (typeof value === 'object') {
		if (value.text) return value.text;
		if (value.result) return value.result;
		if (Array.isArray(value.richText)) return value.richText.map(part => part.text || '').join('');
	}
	return value;
}

function writeImportedWorkbook(filePath, className, names) {
	const workbook = createWorkbook();
	const worksheet = workbook.addWorksheet(sanitizeWorksheetName(className || 'Klasse'));
	fillImportedWorksheet(worksheet, names);
	return workbook.xlsx.writeFile(filePath);
}

function appendImportedClassToWorkbook(filePath, className, names) {
	const workbook = createWorkbook();
	return workbook.xlsx.readFile(filePath).then(() => {
		const worksheetName = sanitizeWorksheetName(className || 'Klasse');
		if (workbook.getWorksheet(worksheetName)) {
			const error = new Error(`Klasse existiert bereits: ${worksheetName}`);
			error.code = 'class-exists';
			throw error;
		}
		const worksheet = workbook.addWorksheet(worksheetName);
		fillImportedWorksheet(worksheet, names);
		return workbook.xlsx.writeFile(filePath);
	});
}

function fillImportedWorksheet(worksheet, names) {
	worksheet.getCell('A1').value = 'repetierer';
	const headers = [
		'Name',
		'Note 1',
		'Note 2',
		'Note 3',
		'Note 4',
		'Note 5',
		'Note 6',
		'Joker',
		'',
		'',
		'Datum 1',
		'Datum 2',
		'Datum 3',
		'Datum 4',
		'Datum 5',
		'Datum 6',
		'Joker Daten'
	];
	headers.forEach((header, index) => {
		worksheet.getCell(5, index + 1).value = header;
	});
	names.forEach((name, index) => {
		const row = index + 6;
		worksheet.getCell('A' + row).value = name;
		worksheet.getCell('H' + row).value = 1;
	});
	worksheet.columns.forEach(column => {
		column.width = 16;
	});
	worksheet.getColumn(1).width = 28;
 require('./jokerDates').migrateWorksheet(worksheet);
 if(getAppSettings().homeworkEnabled)require('./homework').migrateWorksheet(worksheet);
}

function sanitizeWorksheetName(name) {
	const cleaned = String(name || 'Klasse').replace(/[\\/*?:[\]]/g, ' ').trim();
	return (cleaned || 'Klasse').slice(0, 31);
}

function getIsoDate() {
	return new Date().toISOString().slice(0, 10);
}

function formatDateTime(value) {
	try {
		return new Date(value).toLocaleString('de-CH');
	} catch (error) {
		return '';
	}
}

function escapeHtml(value) {
	return String(value === null || value === undefined ? '' : value)
		.replace(/&/g, '&amp;')
		.replace(/</g, '&lt;')
		.replace(/>/g, '&gt;')
		.replace(/"/g, '&quot;')
		.replace(/'/g, '&#39;');
}

function buildReportPayload(comment) {
	const safeComment = typeof comment === 'string' ? comment : '';
	return {
		appId: ANALYTICS_APP_ID,
		type: 'issue',
		message: safeComment || 'User reported a problem in Repetierer',
		sourceType: 'electron',
		severity: 'error',
		version: app.getVersion(),
		environment: isDebugMode ? 'dev' : 'production',
		consoleOutput: getSanitizedReportLog(),
		metadata: {
			windowsUser: getWindowsUserName(),
			clientTimestamp: new Date().toISOString(),
			os: `${os.type()} ${os.release()}`,
			platform: process.platform,
			appName: app.getName()
		}
	};
}

function getWindowsUserName() {
	try {
		return os.userInfo().username || '';
	} catch (error) {
		return process.env.USERNAME || process.env.USER || '';
	}
}

function getSanitizedReportLog() {
	const logs = getLogs();
	if (!logs || !logs.trim()) return '';
	return sanitizeReportLog(logs).slice(-MAX_REPORT_LOG_LENGTH);
}

function sanitizeReportLog(logs) {
	return String(logs)
		.replace(/(authorization|bearer|token|api[_-]?key|password|passwort|secret)(["'\s:=]+)([^"',\s}]+)/gi, '$1$2[REDACTED]')
		.replace(/("(?:filePath|sourcePath|targetPath|backupPath|settingsPath|logPath)"\s*:\s*)"[^"]*"/gi, '$1"[PATH_REDACTED]"')
		.replace(/("(?:filePaths)"\s*:\s*)\[[^\]]*\]/gi, '$1["PATH_REDACTED"]')
		.replace(/("(?:personName|className|name)"\s*:\s*)"[^"]*"/gi, '$1"[REDACTED]"')
		.replace(/[A-Za-z]:\\(?:[^\\\r\n"',}]+\\)*[^\\\r\n"',}]*/g, '[PATH_REDACTED]')
		.replace(/\/(?:Users|home)\/[^\s"',}]+/g, '[PATH_REDACTED]');
}

function getErrorMessage(error) {
	if (!error) return '';
	return error.message || String(error);
}

function reloadExcelFile(event) {
	getProgram().reloadExcel(result => {
		if (result && result.success) {
			logEvent('Excel neu geladen', { filePath: result.filePath, className: result.className });
			sendClassesOrJokerMigration(event, result.worksheets, result.filePath);
			if (!getProgram().getJokerMigrationStatus().needsMigration && !getProgram().getJokerDateMigrationStatus().needsMigration) {
				event.sender.send('excel-reloaded', result);
			}
			event.sender.send('pending-excel-status', getPendingExcelEntries().length);
		} else {
			logEvent('Fehler beim Lesen', result || {});
			event.sender.send('excel-reload-failed', result || { success: false, reason: 'unknown' });
		}
	});
}

function sendClassesOrJokerMigration(event, worksheets, filePath) {
	if (!worksheets) {
		event.sender.send('classes', worksheets, filePath);
		return;
	}

	const migrationStatus = getProgram().getJokerMigrationStatus();
	if (migrationStatus && migrationStatus.needsMigration) {
		logEvent('Joker-Migration erforderlich', migrationStatus);
		event.sender.send('joker-migration-required', migrationStatus, filePath);
		return;
	}

 const dateStatus=getProgram().getJokerDateMigrationStatus();
 if(dateStatus.needsMigration) { event.sender.send('joker-date-migration-required',dateStatus,filePath);return; }
 event.sender.send('classes', worksheets, filePath);
}

require('./studentDossierIpc').registerStudentDossiers({ipcMain,BrowserWindow,dialog,getProgram,getPaths,getSessions:getTeachingSessionStore,getPending:getPendingExcelEntries});
module.exports={getSessionFinishState:()=>sessionFinish.snapshot()};
