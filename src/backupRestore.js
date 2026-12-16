const fs = require('node:fs');
const path = require('node:path');
const { createHash, randomUUID } = require('node:crypto');
const ExcelJS = require('exceljs');
const storage = require('./storage');
const reader = require('./excelReader');
const program = require('./program');
const { markEntriesUndone } = require('./teachingSessions');
const { mergeHistory, setParticipationUndone } = require('./participationHistory');
const { rewindWorkbook } = require('./restoreJournal');

const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const stale = 'Die Datei oder der Verlauf hat sich geändert. Öffne das Backup erneut.';
const locked = 'Schliesse die Excel-Datei und versuche es erneut.';

function planRestore(id) {
	const filePath = program.getCurrentFilePath();
	if (!filePath || !fs.existsSync(filePath)) throw new Error('Öffne zuerst die zugehörige Excel-Datei.');
	const revision = reader.workbookRevision(filePath);
	if (revision === null) throw new Error('Warte, bis die Excel-Datei geladen und gespeichert ist.');
	if (program.getSelectedPerson()?.selectionToken) throw new Error('Schliesse zuerst die offene Repetition ab.');

	const paths = storage.getPaths();
	const history = fs.existsSync(paths.backupPath) ? fs.readFileSync(paths.backupPath) : Buffer.from('{"entries":[]}');
	const backup = JSON.parse(history);
	const sessions = fs.existsSync(paths.teachingSessionsPath) ? fs.readFileSync(paths.teachingSessionsPath) : null;
	const data = sessions && JSON.parse(sessions);
	const entries = mergeHistory(backup.entries, data?.sessions || []);
	const index = entries.findIndex(entry => entry.id === id);
	const target = entries[index];
	if (!id || !target || entries.findLastIndex(entry => entry.id === id) !== index) throw new Error(stale);
	const file = storage.getFileIdentifier(filePath);
	const sameFile = entry => storage.getFileIdentifier(entry.filePath) === file;
	if (!sameFile(target)) throw new Error('Öffne zuerst die Excel-Datei, die beim gewählten Eintrag steht.');
	if ((backup.pendingExcelEntries || []).some(entry => !entry.filePath || sameFile(entry))) {
		throw new Error('Schreibe zuerst die ausstehenden Änderungen über «Excel aktualisieren» in die Datei.');
	}
	if (target.type !== 'participation' && target.excelWriteSucceeded !== true) throw new Error('Dieser Eintrag wurde in Excel nicht bestätigt.');
	const tail = entries.slice(index + 1);
	if (tail.some(entry => !entry.filePath && entry.type !== 'participation' && entry.excelWriteSucceeded !== false)) {
		throw new Error('Ein späterer Eintrag lässt sich keiner Datei zuordnen.');
	}
	const points = tail.filter(entry => entry.type === 'participation' && sameFile(entry));
	const later = tail.filter(entry => entry.type !== 'participation' && sameFile(entry) && entry.excelWriteSucceeded !== false);
	const affected = new Set([...later, ...points].map(entry => entry.id));
	if (affected.size !== later.length + points.length || [...affected].some(key => typeof key !== 'string' || !key) ||
		entries.filter(entry => affected.has(entry.id)).length !== affected.size) throw new Error(stale);
	if (later.some(entry => entry.excelWriteSucceeded !== true)) throw new Error('Der Excel-Status späterer Einträge ist unklar.');

	const active = data?.sessions.findLast(session => !session.endedAt);
	if (active && (!sameFile(active) || (later.length && active.repetitionEntries?.some(entry => !entry.repetitionId)))) {
		throw new Error('Beende zuerst die laufende Session. Ihre Einträge lassen sich diesem Stand nicht sicher zuordnen.');
	}
	const source = fs.realpathSync(filePath);
	const original = fs.readFileSync(source);
	const digest = hash(original);
	const version = hash(JSON.stringify([id, file, revision, digest, hash(history), sessions && hash(sessions)]));
	const excel = later.length > 0 || (!!target.snapshot && digest !== target.snapshot.sha256);
	const preview = { version, count: later.length, points: points.length, full: !!target.snapshot, fileName: path.basename(filePath), excel, unchanged: !excel && !points.length };
	return { preview, paths, source, original, backup, history, sessions, data, active, target, later, points };
}

function checkRoster(workbook, active) {
	if (!active) return;
	const sheet = workbook.getWorksheet(active.className);
	const roster = [...active.presentStudents, ...active.absentStudents].sort((a, b) => a.id - b.id);
	if (!sheet || sheet.getCell('A1').value !== 'repetierer' ||
		roster.some((student, i) => student.id !== i || student.name !== sheet.getCell(i + 6, 1).value) ||
		(roster.length < 25 && sheet.getCell(roster.length + 6, 1).value)) {
		throw new Error('Die Klassenliste hat sich geändert. Beende vor dem Zurückspringen die laufende Session.');
	}
}

async function prepareWorkbook(plan) {
	const { target, later, original } = plan;
	const workbook = new ExcelJS.Workbook();
	let bytes;
	if (target.snapshot) {
		const version = storage.versionPath(target.snapshot.slot);
		if (fs.existsSync(version)) bytes = fs.readFileSync(version);
		if (!bytes || hash(bytes) !== target.snapshot.sha256) {
			throw new Error('Die gesicherte Excel-Datei fehlt oder wurde verändert.');
		}
	} else {
		const copy = new ExcelJS.Workbook();
		await copy.xlsx.load(original);
		rewindWorkbook(copy, target, later);
		bytes = await copy.xlsx.writeBuffer();
	}
	await workbook.xlsx.load(bytes);
	if (workbook.getWorksheet(target.className)?.getCell('A1').value !== 'repetierer') {
		throw new Error('Das gesicherte Klassenblatt ist ungültig.');
	}
	checkRoster(workbook, plan.active);
	return { workbook, bytes };
}

// Stage all changed files next to their originals. Replace Excel last, with no
// asynchronous gap during the commit. Revert profile changes on a failed rename.
function commit(files, safetyCopy) {
	const staged = [], replaced = [];
	try {
		for (const file of files) {
			const temp = path.join(path.dirname(file.path), '.restore-' + randomUUID() + '.tmp');
			staged.push({ ...file, temp });
			fs.writeFileSync(temp, file.after, { flag: 'wx', mode: 0o600 });
		}
		const excel = files.at(-1);
		if (safetyCopy && reader.getFileLockStatus(excel.path).locked) throw new Error(locked);
		for (const file of files) {
			if (!file.before.equals(fs.readFileSync(file.path))) throw new Error(stale);
		}
		if (safetyCopy) {
			fs.writeFileSync(safetyCopy, excel.before, { flag: 'wx', mode: 0o600, flush: true });
			if (!excel.before.equals(fs.readFileSync(excel.path))) throw new Error(stale);
		}
		for (const file of staged) {
			fs.renameSync(file.temp, file.path);
			replaced.push(file);
		}
	} catch (error) {
		for (const file of replaced.reverse()) {
			fs.writeFileSync(file.temp, file.before, { flag: 'wx', mode: 0o600 });
			fs.renameSync(file.temp, file.path);
		}
		throw error;
	} finally {
		for (const { temp } of staged) {
			if (fs.existsSync(temp)) fs.unlinkSync(temp);
		}
	}
}

async function restore(id, version) {
	const plan = planRestore(id);
	if (plan.preview.version !== version || plan.preview.unchanged) throw new Error(stale);
	if (plan.preview.excel && reader.getFileLockStatus(plan.source).locked) throw new Error(locked);
	const { workbook, bytes } = plan.preview.excel ? await prepareWorkbook(plan) : {};
	if (planRestore(id).preview.version !== version) throw new Error(stale);

	const { paths, source, original, backup, history, sessions, data, active, later, points } = plan;
	const changes = [];
	for (const entry of points) setParticipationUndone(data.sessions, entry, true);
	if (data && (markEntriesUndone(data.sessions, later, true) || points.length)) {
		changes.push({ path: paths.teachingSessionsPath, before: sessions, after: JSON.stringify(data, null, 2) });
	}
	const removedIds = [...later, ...points].map(entry => entry.id);
	if (!workbook) {
		commit(changes);
		return { removedIds };
	}
	const parsed = path.parse(source);
	const stamp = new Date().toISOString().replace(/[:.]/g, '-');
	const safetyCopy = path.join(parsed.dir, `${parsed.name}.vor-wiederherstellung-${stamp}-${randomUUID().slice(0, 8)}${parsed.ext}`);
	if (later.length) {
		const removed = new Set(removedIds);
		backup.entries = backup.entries.filter(entry => !removed.has(entry.id));
		// Preserve displaced journal data independently of the rotating workbook slots.
		backup.restorations ||= [];
		backup.restorations.push({ id, safetyCopy, createdAt: new Date().toISOString(),
			entries: later.map(({ snapshot, ...entry }) => entry) });
		changes.push({ path: paths.backupPath, before: history, after: JSON.stringify(backup, null, 2) });
		if (later.some(entry => entry.type === 'joker') && fs.existsSync(paths.settingsPath)) {
			const before = fs.readFileSync(paths.settingsPath);
			const settings = JSON.parse(before);
			for (const entry of later) {
				if (entry.type === 'joker') delete settings.wiggersRulePenalties?.[`${entry.filePath}::${entry.className}::${entry.personId}`];
			}
			changes.push({ path: paths.settingsPath, before, after: JSON.stringify(settings, null, 2) });
		}
	}
	changes.push({ path: source, before: original, after: bytes });
	commit(changes, safetyCopy);
	program.adoptRestoredWorkbook(workbook, active?.className);
	return { safetyCopy, removedIds };
}

module.exports = { preview: id => planRestore(id).preview, restore };
