const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const Module = require('node:module');
const Excel = require('exceljs');
const homework = require('../src/homework');
const { createTeachingSessionStore } = require('../src/teachingSessions');

// Only redirect Electron's profile. All Excel, history and session operations are real.
let profile;
const load = Module._load;
Module._load = function (request, ...args) {
	return request === 'electron' ? { app: { getPath: () => profile } } : load.call(this, request, ...args);
};
const storage = require('../src/storage');
Module._load = load;
const program = require('../src/program');
const { preview, restore } = require('../src/backupRestore');

async function fixture(t) {
	const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'repetierer-restore-'));
	t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
	profile = path.join(dir, 'profile');
	const file = path.join(dir, 'Klasse.xlsx');
	const other = path.join(dir, 'other', 'Klasse.xlsx');
	const book = new Excel.Workbook();
	const sheet = book.addWorksheet('3a');
	sheet.getCell('A1').value = 'repetierer';
	sheet.getCell('A6').value = 'Anna';
	sheet.getCell('B6').value = 4;
	sheet.getCell('K6').value = '01.12.2026';
	sheet.getCell('H6').value = 1;
	homework.migrateWorksheet(sheet);
	book.addWorksheet('Notizen').getCell('A1').value = 'Original';
	await book.xlsx.writeFile(file);
	fs.mkdirSync(path.dirname(other));
	fs.copyFileSync(file, other);
	storage.saveExcelFilePath(file);
	await new Promise(resolve => program.setFile(file, resolve));
	await new Promise(resolve => program.setClass('3a', resolve));
	const paths = storage.getPaths();
	const store = createTeachingSessionStore(paths.teachingSessionsPath);
	const start = (source = file) => store.startSession('3a', program.getClassPersons('3a'), [], source).session.id;
	const history = () => storage.getBackupPreview(100, store.readData().sessions).entries;
	const grade = {
		type: 'grade', grade: 4, date: '01.12.2026', className: '3a', personId: 0,
		personName: 'Anna', filePath: file, excelWriteSucceeded: true, repetitionId: 'initial'
	};
	const original = fs.readFileSync(file);
	return { file, other, paths, store, start, history, grade, original, book };
}

async function recordGrade(value) {
	program.selectSpecificPerson(0);
	const entry = await new Promise(resolve => program.saveGrade(value, (_, entry) => resolve(entry)));
	program.cancelRepetitionTiming();
	assert.equal(entry.excelWriteSucceeded, true);
	return storage.addBackupEntry(entry);
}

test('restores exact snapshot bytes, session records and Joker state without touching a second workbook', async t => {
	const { file, other, store, start, history, grade, original } = await fixture(t);
	const target = storage.addBackupEntry(grade);
	const foreign = storage.addBackupEntry({ ...grade, filePath: other, repetitionId: 'other' });
	const otherId = start(other);
	store.addParticipation(otherId, 0, 3);
	store.endSession(otherId);
	const otherSession = store.readData().sessions[0];
	const currentId = start();
	store.addRepetition(currentId, grade);
	const next = await recordGrade(6);
	store.addRepetition(currentId, next);
	const presentation = storage.addBackupEntry(await new Promise(resolve => program.saveHomework(0, 5, resolve)));
	assert.equal(presentation.excelWriteSucceeded, true);
	store.addHomework(currentId, presentation);
	program.selectSpecificPerson(0);
	const joker = storage.addBackupEntry(await new Promise(resolve => program.setJoker((_, entry) => resolve(entry))));
	program.cancelRepetitionTiming();
	assert.equal(joker.excelWriteSucceeded, true);
	store.addRepetition(currentId, joker);
	store.addParticipation(currentId, 0, 5);
	const point = history().find(item => item.sessionId === currentId);
	const otherKey = other + '::3a::0';
	const until = Date.now() + 60000;
	storage.saveWiggersRulePenalty(otherKey, until);
	assert.ok(storage.getWiggersRulePenalties()[file + '::3a::0']);
	const waiting = storage.addPendingExcelEntry({ ...foreign, excelWriteSucceeded: false });
	const manual = new Excel.Workbook();
	await manual.xlsx.readFile(file);
	manual.getWorksheet('Notizen').getCell('A1').value = 'Spätere Bearbeitung';
	await manual.xlsx.writeFile(file);
	const before = fs.readFileSync(file);
	const plan = preview(target.id);
	assert.equal(plan.full, true);
	assert.equal(plan.count, 3);
	assert.equal(plan.points, 1);
	assert.equal(plan.excel, true);
	const result = await restore(target.id, plan.version);
	assert.deepEqual(new Set(result.removedIds), new Set([next.id, presentation.id, joker.id, point.id]));
	assert.deepEqual(fs.readFileSync(result.safetyCopy), before);
	assert.deepEqual(fs.readFileSync(file), original);
	assert.deepEqual(fs.readFileSync(other), original);
	assert.equal(program.getCurrentClass(), '3a');
	assert.equal(program.getSelectedPerson(), null);
	assert.deepEqual(program.getStudentGradeHistory('3a', 0).grades.map(g => g.grade), [4]);
	assert.deepEqual(program.getStudentGradeHistory('3a', 0).homeworkGrades, []);
	assert.equal(program.getPersons()[0].joker, 1);
	assert.equal(program.getProbabilities()[0].wiggersRuleActive, false);
	assert.deepEqual(storage.getWiggersRulePenalties(), { [otherKey]: until });
	const active = store.getActiveSession();
	assert.deepEqual(active.repetitionEntries.map(e => !!e.undone), [false, true, true]);
	assert.equal(active.homeworkEntries[0].undone, true);
	assert.equal(active.participationEntries.length, 0);
	assert.equal(active.undoneParticipationEntries[0].id, point.participationId);
	assert.deepEqual(store.readData().sessions[0], otherSession);
	assert.deepEqual(storage.getPendingExcelEntries(), [waiting]);
	const backup = storage.getBackup();
	assert.deepEqual(backup.entries, [target, foreign]);
	assert.equal(backup.restorations[0].safetyCopy, result.safetyCopy);
	assert.deepEqual(backup.restorations[0].entries.map(e => e.id), [next.id, presentation.id, joker.id]);
	assert.equal(preview(target.id).unchanged, true);
});

test('a participation target retains its own points and reverses only later grades and points', async t => {
	const { file, store, start, history, grade } = await fixture(t);
	const sessionId = start();
	const saved = storage.addBackupEntry(grade);
	store.addParticipation(sessionId, 0, 4);
	const target = history().find(item => item.type === 'participation');
	const next = await recordGrade(5.5);
	store.addRepetition(sessionId, next);
	store.addParticipation(sessionId, 0, 1);
	const before = fs.readFileSync(file);
	const plan = preview(target.id);
	assert.equal(plan.full, false);
	assert.equal(plan.count, 1);
	assert.equal(plan.points, 1);
	const result = await restore(target.id, plan.version);
	assert.deepEqual(fs.readFileSync(result.safetyCopy), before);
	const restored = new Excel.Workbook();
	await restored.xlsx.readFile(file);
	const sheet = restored.getWorksheet('3a');
	assert.equal(sheet.getCell('B6').value, grade.grade);
	assert.equal(sheet.getCell('C6').value, null);
	assert.equal(sheet.getCell('L6').value, null);
	assert.equal(restored.getWorksheet('Notizen').getCell('A1').value, 'Original');
	assert.deepEqual(history(), [saved, target]);
	assert.equal(store.getActiveSession().repetitionEntries[0].undone, true);
	assert.equal(store.getParticipationSummary('3a')[0].averagePoints, 4);
});

test('points-only rollback works without backup.json and does not write to Excel', async t => {
	const { file, paths, store, start, history, original } = await fixture(t);
	const id = start();
	store.addParticipation(id, 0, 3);
	store.addParticipation(id, 0, 6);
	const [first, last] = history();
	assert.equal(fs.existsSync(paths.backupPath), false);
	const plan = preview(first.id);
	assert.equal(plan.excel, false);
	assert.equal(plan.points, 1);
	const result = await restore(first.id, plan.version);
	assert.deepEqual(result.removedIds, [last.id]);
	assert.equal(result.safetyCopy, undefined);
	assert.equal(fs.existsSync(paths.backupPath), false);
	assert.deepEqual(fs.readFileSync(file), original);
	assert.deepEqual(history(), [first]);
	assert.throws(() => preview(last.id));
	store.changeParticipation(last, false);
	assert.deepEqual(history(), [first, last]);
});

test('the latest snapshot can restore a manual edit once a conflicting live roster is closed', async t => {
	const { file, store, book, grade, original } = await fixture(t);
	const target = storage.addBackupEntry(grade);
	book.getWorksheet('3a').getCell('A6').value = 'Ben';
	await book.xlsx.writeFile(file);
	const edited = fs.readFileSync(file);
	await new Promise(resolve => program.setFile(file, resolve));
	const session = store.startSession('3a', program.getClassPersons('3a'), [], file).session;
	const plan = preview(target.id);
	assert.equal(plan.count, 0);
	assert.equal(plan.unchanged, false);
	await assert.rejects(restore(target.id, plan.version), /Klassenliste/);
	assert.deepEqual(fs.readFileSync(file), edited);
	store.endSession(session.id);
	const { safetyCopy } = await restore(target.id, preview(target.id).version);
	assert.deepEqual(fs.readFileSync(safetyCopy), edited);
	assert.deepEqual(fs.readFileSync(file), original);
	assert.equal(program.getClassPersons('3a')[0].name, 'Anna');
	assert.deepEqual(storage.getBackup().entries, [target]);
});

test('refuses unknown, duplicate, missing-file, wrong-file, unconfirmed, pending and locked targets safely', async t => {
	const { file, other, grade, paths, original } = await fixture(t);
	const target = storage.addBackupEntry(grade);
	const foreign = storage.addBackupEntry({ ...grade, filePath: other });
	const failed = storage.addBackupEntry({ ...grade, excelWriteSucceeded: false });
	assert.throws(() => preview('missing'), /Verlauf/);
	assert.throws(() => preview(foreign.id), /Excel-Datei/);
	assert.throws(() => preview(failed.id), /bestätigt/);
	const waiting = storage.addPendingExcelEntry(failed);
	assert.throws(() => preview(target.id), /Excel aktualisieren/);
	storage.removePendingExcelEntries([waiting.id]);
	storage.addBackupEntry(grade);
	program.selectSpecificPerson(0);
	assert.throws(() => preview(target.id), /Repetition/);
	program.cancelRepetitionTiming();
	const { version } = preview(target.id);
	const historyBefore = fs.readFileSync(paths.backupPath);
	fs.writeFileSync(path.join(path.dirname(file), '~$Klasse.xlsx'), 'lock');
	await assert.rejects(restore(target.id, version), /Schliesse/);
	assert.deepEqual(fs.readFileSync(file), original);
	assert.deepEqual(fs.readFileSync(paths.backupPath), historyBefore);
	fs.writeFileSync(paths.backupPath, JSON.stringify({ entries: [target, target] }));
	assert.throws(() => preview(target.id), /Verlauf/);
	fs.renameSync(file, file + '.moved');
	assert.throws(() => preview(target.id), /Excel-Datei/);
});

test('stale confirmation after file or session changes and a corrupt snapshot leave the originals intact', async t => {
	const { file, grade, paths, book, start, store } = await fixture(t);
	const target = storage.addBackupEntry(grade);
	const old = preview(target.id);
	assert.equal(old.unchanged, true);
	book.getWorksheet('Notizen').getCell('A1').value = 'Bearbeitet';
	await book.xlsx.writeFile(file);
	await assert.rejects(restore(target.id, old.version), /Verlauf/);
	const edited = preview(target.id);
	assert.equal(edited.count, 0);
	assert.equal(edited.excel, true);
	const sessionId = start();
	store.addParticipation(sessionId, 0, 2);
	await assert.rejects(restore(target.id, edited.version), /Verlauf/);
	const current = preview(target.id);
	const sources = [file, paths.teachingSessionsPath, paths.backupPath];
	const before = sources.map(source => fs.readFileSync(source));
	fs.writeFileSync(storage.versionPath(target.snapshot.slot), 'broken');
	await assert.rejects(restore(target.id, current.version), /gesicherte Excel-Datei/);
	assert.deepEqual(sources.map(source => fs.readFileSync(source)), before);
});

test('a failed final Excel replacement rolls back already replaced profile files', async t => {
	const { file, grade, paths, store, start } = await fixture(t);
	const target = storage.addBackupEntry(grade);
	const sessionId = start();
	const next = await recordGrade(5);
	store.addRepetition(sessionId, next);
	const sources = [file, paths.teachingSessionsPath, paths.backupPath];
	const before = sources.map(source => fs.readFileSync(source));
	const rename = fs.renameSync;
	const real = fs.realpathSync(file);
	fs.renameSync = (from, to) => {
		if (to === real) throw new Error('simulated rename failure');
		return rename(from, to);
	};
	try {
		await assert.rejects(restore(target.id, preview(target.id).version), /simulated rename failure/);
	} finally {
		fs.renameSync = rename;
	}
	assert.deepEqual(sources.map(source => fs.readFileSync(source)), before);
	assert.equal(program.getStudentGradeHistory('3a', 0).grades.length, 2);
	for (const dir of [path.dirname(file), profile]) assert.equal(fs.readdirSync(dir).some(name => name.startsWith('.restore-')), false);
});

test('one queued batch creates one exact version and the intermediate grade stays recoverable', async t => {
	const { file, grade } = await fixture(t);
	const queued = [5, 6].map((value, index) => storage.addPendingExcelEntry(storage.addBackupEntry({
		...grade, grade: value, repetitionId: 'queued-' + index, date: '02.12.2026',
		excelWriteSucceeded: false, excelWriteReason: 'excel-locked', awardExtraJoker: false
	})));
	const result = await new Promise(resolve => program.applyPendingExcelEntries(queued, resolve));
	assert.equal(result.success, true);
	assert.deepEqual(result.applied, queued.map(entry => entry.id));
	storage.markPendingExcelApplied(result.applied);
	const [first, last] = storage.getBackup().entries;
	assert.deepEqual(storage.getPendingExcelEntries(), []);
	assert.equal(first.snapshot, undefined);
	assert.deepEqual(fs.readFileSync(storage.versionPath(last.snapshot.slot)), fs.readFileSync(file));
	await restore(first.id, preview(first.id).version);
	assert.deepEqual(program.getStudentGradeHistory('3a', 0).grades.map(item => item.grade), [4, 5]);
	assert.deepEqual(storage.getBackup().entries.map(item => item.id), [first.id]);
});

test('version rotation preserves the latest 100 confirmed workbooks and the older journal', async t => {
	const { grade } = await fixture(t);
	for (let i = 0; i < 102; i++) storage.addBackupEntry(grade);
	const entries = storage.getBackup().entries;
	assert.equal(entries.length, 102);
	assert.ok(entries.slice(0, 2).every(item => !item.snapshot));
	const recent = storage.getBackupPreview().entries;
	assert.equal(recent.length, 100);
	assert.equal(new Set(recent.map(item => item.snapshot.slot)).size, 100);
	for (const { snapshot } of recent) {
		const bytes = fs.readFileSync(storage.versionPath(snapshot.slot));
		assert.equal(require('node:crypto').createHash('sha256').update(bytes).digest('hex'), snapshot.sha256);
	}
});

test('a duplicated id in later history cannot displace an unrelated workbook entry', async t => {
	const { paths, grade, file, original, other } = await fixture(t);
	const target = storage.addBackupEntry(grade);
	const last = storage.addBackupEntry(grade);
	const backup = storage.getBackup();
	backup.entries.push({ ...last, filePath: other });
	fs.writeFileSync(paths.backupPath, JSON.stringify(backup));
	assert.throws(() => preview(target.id), /Verlauf/);
	assert.deepEqual(fs.readFileSync(file), original);
	assert.deepEqual(storage.getBackup(), backup);
});
