const { getJokerDateMigrationStatus, migrate_joker_dates, init, read, read_editor_persons, read_grade_history, get_class_names, read_class_statistics, write_grade, write_joker, edit_persons, apply_entries, undo_entry, getJokerMigrationStatus, migrate_jokers, award_extra_jokers_after_three } = require('./excelReader.js');
const { getAppSettings, getBackup, getFileMigrationStatus, getWiggersRulePenalties, markFileMigrationCompleted, saveWiggersRulePenalty, removeWiggersRulePenalty } = require('./storage.js');
const repetitionTimer = require('./repetitionTimer').createRepetitionTimer();
const homework = require('./homework');
let cls;
let persons;
let person;
let filePath;
const absences = new Set();
let absenceDate = getFormattedDate();
const wiggersRulePenalties = new Map();
const EXTRA_JOKER_MIGRATION_ID = 'extra-joker-after-three-existing-data';

function getCurrentSettings() {return require('./storage').getClassSettings(filePath,cls);}

// set the file
function setFile(file, callback) {
	repetitionTimer.cancel();
	if(file!==filePath){cls=undefined;persons=undefined;person=undefined;}
	filePath = file;
	init(file, (r) => {
		callback(r);
	});
}

// set the class
function setClass(clss, callback) {
	repetitionTimer.cancel();
	cls = clss;
	persons = read(cls);
	callback(!persons);
}

// get all persons for manual selection
function getPersons() {
	return filterAbsentPersons(persons);
}

function getSelectedPerson() {
	return person ? { id: person.id, name: person.name, selectionToken: repetitionTimer.token } : null;
}

function getEditorPersons() {
	if (!cls) return [];
	return read_editor_persons(cls) || [];
}

function getClassPersons(className) {
	if (!className) return [];
	return read_editor_persons(className) || [];
}

function getClasses() {
	return get_class_names();
}

function getStudentGradeHistory(className, studentId) {
	return read_grade_history(className, studentId);
}

function getClassStatistics() {
	return require('./classStats').withRepetitionDurations(read_class_statistics() || [], getBackup().entries || [], filePath);
}

function getAbsencePersons() {
	resetAbsencesIfDateChanged();
	return getEditorPersons().map(e => ({
		id: e.id,
		name: e.name,
		grades: e.grades,
		joker: Number(e.joker || 0),
		absent: isPersonAbsent(e.id)
	}));
}

function setAbsences(absentIds, callback) {
	resetAbsencesIfDateChanged();
	if (!cls) {
		callback({ success: false, reason: 'no-class-selected' });
		return;
	}

	const absentIdSet = new Set((absentIds || []).map(id => Number(id)));
	const prefix = getAbsenceKeyPrefix();
	Array.from(absences).forEach(key => {
		if (key.startsWith(prefix)) absences.delete(key);
	});
	absentIdSet.forEach(id => {
		if (Number.isFinite(id)) absences.add(getAbsenceKey(id));
	});

	callback({
		success: true,
		count: absentIdSet.size,
		persons: getAbsencePersons()
	});
}

function getProbabilities() {
	const weightedPersons = getWeightedPersons();
	const totalWeight = weightedPersons.reduce((sum, e) => sum + e.weight, 0);

	return weightedPersons.map(e => ({
		id: e.person.id,
		name: e.person.name,
		grades: e.person.grades,
		joker: Number(e.person.joker || 0),
		weight: e.weight,
		boostedNeverSelected: e.boostedNeverSelected,
		wiggersRuleActive: e.wiggersRuleActive,
		wiggersRuleRemainingMinutes: e.wiggersRuleRemainingMinutes,
		probability: totalWeight > 0 ? e.weight / totalWeight : 0
	}));
}

// select a specific person manually
function selectSpecificPerson(personId) {
	repetitionTimer.cancel();
	person = filterAbsentPersons(persons).find(p => p.id === personId);
	if (person) repetitionTimer.select();
	return person ? getPersonResult(person) : null;
}

// select a random person (based on the amount of grades)
function selectPerson() {
	repetitionTimer.cancel();
	if (!persons || persons.length === 0) return null;

	const weightedPersons = getWeightedPersons();
	const selectablePersons = weightedPersons.filter(e => e.weight > 0);
	if (selectablePersons.length === 0) return null;
	const totalWeight = selectablePersons.reduce((sum, e) => sum + e.weight, 0);
	let randomWeight = Math.random() * totalWeight;
	person = null;

	for (let i = 0; i < selectablePersons.length; i++) {
		randomWeight -= selectablePersons[i].weight;
		if (randomWeight <= 0) {
			person = selectablePersons[i].person;
			break;
		}
	}

	if (!person) person = selectablePersons[selectablePersons.length - 1].person;
	repetitionTimer.select();
	return getPersonResult(person);
}

function getWeightedPersons() {
	const settings = getCurrentSettings();
	const storedPenalties = getWiggersRulePenalties();
	const decreaseFactor = settings.probabilityDecreaseFactor;

	if (!persons || persons.length === 0) return [];

	return filterAbsentPersons(persons).map(e => {
		let weight = Math.pow(decreaseFactor, 6 - e.grades);
		const boostedNeverSelected = settings.boostNeverSelected && e.grades === 0;
		if (boostedNeverSelected) {
			weight *= settings.neverSelectedBoostFactor;
		}
		const wiggersRule = getWiggersRuleState(e.id, settings, storedPenalties);
		if (wiggersRule.active) {
			weight = 0;
		}

		return {
			person: e,
			weight: weight,
			boostedNeverSelected: boostedNeverSelected,
			wiggersRuleActive: wiggersRule.active,
			wiggersRuleRemainingMinutes: wiggersRule.remainingMinutes
		};
	});
}

function getPersonResult(selectedPerson) {
	const remainingJokers = Number(selectedPerson.joker || 0);
	const jokerUnavailable = remainingJokers <= 0;
	return [selectedPerson.name, jokerUnavailable];
}

// save the new grade to the file
function saveGrade(grade, callback) {
	const settings = getCurrentSettings();
	const awardExtraJoker = settings.extraJokerAfterThreeGrades && person.grades < 3 && person.grades + 1 >= 3;
	const entry = {
		type: 'grade',
		repetitionId: require('node:crypto').randomUUID(),
		durationMs: repetitionTimer.capture(),
		className: cls,
		filePath: filePath,
		personId: person.id,
		personName: person.name,
		grade: grade,
		awardExtraJoker: awardExtraJoker,
		date: getFormattedDate()
	};

	write_grade(cls, person, grade, (p, result) => {
		if (p) persons = p;
		callback(undefined, {
			...entry,
			excelWriteSucceeded: !!(result && result.success),
			excelWriteError: result && result.error,
			excelWriteReason: result && result.reason
		})
	}, awardExtraJoker);
}

function saveHomework(personId,grade,callback) {
 const settings=getCurrentSettings(),reader=require('./excelReader');
 const student=getClassPersons(cls).find(p=>p.id===personId);
 if(!settings.homeworkEnabled || !student || !homework.validGrade(grade))return callback(null);
 const pending=require('./storage').getPendingExcelEntries().filter(e=>e.type==='homework' && e.filePath===filePath && e.className===cls);
 const history=reader.read_homework(cls).find(p=>p.id===personId)?.homework||[];
 const count=history.length+pending.filter(e=>e.personId===personId && !history.some(h=>h.id===e.homeworkId)).length;
 const id=require('node:crypto').randomUUID();
 const entry={id,homeworkId:id,type:'homework',voluntary:true,className:cls,filePath,personId,personName:student.name,grade,weight:settings.homeworkWeight,awardExtraJoker:(count+1)%settings.homeworkJokerThreshold===0,date:getFormattedDate()};
 const done=result=>{if(result.success)persons=read(cls);callback({...entry,excelWriteSucceeded:!!result.success,excelWriteReason:result.reason,excelWriteError:result.error});};
 if(pending.length)return done({success:false,reason:'excel-locked',error:'Frühere Hausaufgabeneinträge warten noch auf Excel.'});
 reader.apply_entries(cls,[entry],(_people,result)=>done(result));
}

// save the joker to the file
function setJoker(callback) {
	const entry = {
		type: 'joker',
		repetitionId: require('node:crypto').randomUUID(),
		className: cls,
		filePath: filePath,
		personId: person.id,
		personName: person.name,
		date: getFormattedDate()
	};

    write_joker(cls, person, (p, result) => {
        if (p) persons = p;
		if (result && (result.success || ['excel-locked', 'excel-write-failed'].includes(result.reason))) {
			activateWiggersRule(person.id);
		}
		if (callback) {
			callback(undefined, {
				...entry,
				excelWriteSucceeded: !!(result && result.success),
				excelWriteError: result && result.error,
				excelWriteReason: result && result.reason
			});
		}
    });

}

function saveEditorPersons(editorPersons, callback, className = cls) {
	if (!className || !(getClasses() || []).includes(className)) {
		callback({ success: false, reason: 'no-class-selected' });
		return;
	}

	edit_persons(className, editorPersons, (p, result) => {
		if (result && result.success && cls) persons = read(cls) || [];
		callback(result || { success: false, reason: 'unknown' });
	});
}

function migrateJokers(callback) {
	migrate_jokers(result => {
		if (result && result.success && cls) {
			persons = read(cls);
		}
		callback(result);
	});
}

function getExtraJokerMigrationStatus(className=cls) {
	const legacy=getFileMigrationStatus(filePath,EXTRA_JOKER_MIGRATION_ID);
	const status = legacy.completed ? legacy : getFileMigrationStatus(filePath, EXTRA_JOKER_MIGRATION_ID+':'+className);
	return {
		hasFile: !!(status && status.hasFile),
		completed: !!(status && status.completed),
		completedAt: status && status.completedAt
	};
}

function migrateExtraJokersAfterThree(callback,className=cls) {
	const status = getExtraJokerMigrationStatus(className);
	if (!status.hasFile) {
		callback({ success: false, reason: 'no-file-selected', updatedPersons: 0, status: status });
		return;
	}
	if (status.completed) {
		callback({ success: false, reason: 'already-completed', updatedPersons: 0, status: status });
		return;
	}

	award_extra_jokers_after_three(result => {
		if (result && result.success) {
			markFileMigrationCompleted(filePath, EXTRA_JOKER_MIGRATION_ID+':'+className, {
				updatedPersons: result.updatedPersons || 0
			});
			if (cls) persons = read(cls);
			callback(Object.assign({}, result, { status: getExtraJokerMigrationStatus(className) }));
			return;
		}

		callback(result || { success: false, reason: 'unknown', updatedPersons: 0, status: getExtraJokerMigrationStatus(className) });
	},className);
}

function sameWorkbook(entry) {const identify=require('./storage').getFileIdentifier;return !entry?.filePath || identify(entry.filePath)===identify(filePath);}
function applyPendingExcelEntries(entries, callback) {
 entries=(entries||[]).filter(sameWorkbook);
	if (!cls) {
		callback({ success: false, reason: 'no-class-selected', applied: [] });
		return;
	}

	apply_entries(cls, entries, (p, result) => {
		if (p) persons = p;
		callback(result || { success: false, reason: 'unknown', applied: [] });
	});
}

function undoLastExcelEntry(entry, callback) {
 if(!sameWorkbook(entry))return callback({success:false,reason:'other-workbook'});
	if (!cls) {
		callback({ success: false, reason: 'no-class-selected' });
		return;
	}

	undo_entry(cls, entry, (p, result) => {
		if (p) persons = p;
		if (result && result.success && entry && entry.type === 'joker') {
			deactivateWiggersRule(entry.personId);
		}
		callback(result || { success: false, reason: 'unknown' });
	});
}

function redoExcelEntry(entry, callback) {
 if(!sameWorkbook(entry))return callback({success:false,reason:'other-workbook',applied:[]});
	if (!cls) {
		callback({ success: false, reason: 'no-class-selected', applied: [] });
		return;
	}

	apply_entries(cls, [entry], (p, result) => {
		if (p) persons = p;
		if (result && result.success && entry && entry.type === 'joker') {
			activateWiggersRule(entry.personId);
		}
		callback(result || { success: false, reason: 'unknown', applied: [] });
	});
}

function reloadExcel(callback) {
	if (!filePath) {
		callback({ success: false, reason: 'no-file-selected' });
		return;
	}

	init(filePath, worksheets => {
		if (!worksheets) {
			callback({ success: false, reason: 'excel-read-failed' });
			return;
		}

		if (cls) {
			persons = read(cls);
		}

		callback({
			success: true,
			worksheets: worksheets,
			filePath: filePath,
			className: cls,
			hasClass: !!cls
		});
	});
}

function getCurrentFilePath() {
	return filePath;
}

function adoptRestoredWorkbook(workbook, activeClass) {
	require('./excelReader').adoptRestoredWorkbook(workbook);
	repetitionTimer.cancel();
	person = undefined;
	cls = activeClass;
	persons = cls ? read(cls) : undefined;
	// Reload the persisted, file- and class-specific penalties on the next selection.
	wiggersRulePenalties.clear();
}

function getCurrentClass() {
	return cls;
}

function getFormattedDate() {
	const currentDate = new Date();
	return `${String(currentDate.getDate()).padStart(2, '0')}.${String(currentDate.getMonth() + 1).padStart(2, '0')}.${currentDate.getFullYear()}`;
}

function filterAbsentPersons(personList) {
	if (!personList) return personList;
	resetAbsencesIfDateChanged();
	return personList.filter(e => !isPersonAbsent(e.id));
}

function isPersonAbsent(personId) {
	if (!cls) return false;
	return absences.has(getAbsenceKey(personId));
}

function getAbsenceKeyPrefix() {
	resetAbsencesIfDateChanged();
	return `${cls}::${getFormattedDate()}::`;
}

function getAbsenceKey(personId) {
	return `${getAbsenceKeyPrefix()}${Number(personId)}`;
}

function resetAbsencesIfDateChanged() {
	const today = getFormattedDate();
	if (absenceDate === today) return;
	absences.clear();
	absenceDate = today;
}

function activateWiggersRule(personId) {
	const settings = getCurrentSettings();
	if (!settings.wiggersRuleEnabled) return;
	const expiresAt = Date.now() + (settings.wiggersRuleDurationMinutes * 60 * 1000);
	const key = getWiggersRuleKey(personId);
	wiggersRulePenalties.set(key, expiresAt);
	saveWiggersRulePenalty(key, expiresAt);
}

function activateWiggersRuleForEntry(entry) {
	if (entry && entry.type === 'joker') {
		activateWiggersRule(entry.personId);
	}
}

function deactivateWiggersRule(personId) {
	const key = getWiggersRuleKey(personId);
	wiggersRulePenalties.delete(key);
	removeWiggersRulePenalty(key);
}

function deactivateWiggersRuleForEntry(entry) {
	if (entry && entry.type === 'joker') {
		deactivateWiggersRule(entry.personId);
	}
}

function clearWiggersRulePenalties() {
	wiggersRulePenalties.clear();
}

function getWiggersRuleState(personId, settings, storedPenalties) {
	if (!settings.wiggersRuleEnabled) {
		return { active: false, remainingMinutes: 0 };
	}

	const key = getWiggersRuleKey(personId);
	const expiresAt = wiggersRulePenalties.get(key) || (storedPenalties && storedPenalties[key]);
	if (!expiresAt) return { active: false, remainingMinutes: 0 };

	const remainingMs = expiresAt - Date.now();
	if (remainingMs <= 0) {
		wiggersRulePenalties.delete(key);
		removeWiggersRulePenalty(key);
		return { active: false, remainingMinutes: 0 };
	}

	wiggersRulePenalties.set(key, expiresAt);

	return {
		active: true,
		remainingMinutes: Math.ceil(remainingMs / 60000)
	};
}

function getWiggersRuleKey(personId) {
	return `${filePath || ''}::${cls || ''}::${Number(personId)}`;
}

module.exports = {
	adoptRestoredWorkbook,
 getCurrentSettings,
 saveHomework,
 getHomeworkStatus:()=>require('./excelReader').getHomeworkStatus(),
 getHomeworkPersons:()=>require('./excelReader').read_homework(cls).map(person=>{const pending=require('./storage').getPendingExcelEntries().filter(e=>e.type==='homework' && e.filePath===filePath && e.className===cls && e.personId===person.id && !person.homework.some(h=>h.id===e.homeworkId));return {...person,homework:[...person.homework,...pending.map(homework.pendingPresentation)]};}),
 migrateHomework:(fingerprint,callback)=>require('./excelReader').migrate_homework(fingerprint,result=>{if(result.success && cls)persons=read(cls);callback(result);}),
	startRepetitionTiming: token => repetitionTimer.ready(token),
	cancelRepetitionTiming: () => repetitionTimer.cancel(),
 getJokerDateMigrationStatus,
 migrateJokerDates: (fingerprint,callback) => migrate_joker_dates(fingerprint,result=>{
   if(result.success && cls && result.worksheets.includes(cls)) persons=read(cls);
   callback(result);
 }),
	getClasses,
	getStudentGradeHistory,
	setFile: setFile,
	setClass: setClass,
	selectPerson: selectPerson,
	saveGrade: saveGrade,
	setJoker: setJoker,
	saveEditorPersons: saveEditorPersons,
	applyPendingExcelEntries: applyPendingExcelEntries,
	reloadExcel: reloadExcel,
	getCurrentFilePath: getCurrentFilePath,
	getCurrentClass: getCurrentClass,
	getJokerMigrationStatus: getJokerMigrationStatus,
	migrateJokers: migrateJokers,
	getExtraJokerMigrationStatus: getExtraJokerMigrationStatus,
	migrateExtraJokersAfterThree: migrateExtraJokersAfterThree,
	getPersons: getPersons,
	getSelectedPerson: getSelectedPerson,
	getEditorPersons: getEditorPersons,
	getClassPersons: getClassPersons,
	getClassStatistics: getClassStatistics,
	getProbabilities: getProbabilities,
	selectSpecificPerson: selectSpecificPerson,
	getAbsencePersons: getAbsencePersons,
	setAbsences: setAbsences,
	undoLastExcelEntry: undoLastExcelEntry,
	redoExcelEntry: redoExcelEntry,
	activateWiggersRuleForEntry: activateWiggersRuleForEntry,
	deactivateWiggersRuleForEntry: deactivateWiggersRuleForEntry,
	clearWiggersRulePenalties: clearWiggersRulePenalties,
}
