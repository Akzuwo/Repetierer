const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');
const crypto = require('node:crypto');
const jokerDates = require('./jokerDates');
const homework = require('./homework');
const { spawnSync } = require('child_process');
const { buildClassStatistics } = require('./classStats.js');
let f;
let wb;
let ws;
let workbookIO = 0;
let revision = 0;

function trackWorkbookIO(promise) {
	revision++;
	workbookIO++;
	return promise.finally(() => { workbookIO--; });
}

function workbookRevision(file) {
	return wb && f === file && !workbookIO ? revision : null;
}

function adoptRestoredWorkbook(workbook) {
	wb = workbook;
	ws = undefined;
	revision++;
}

// initialize the workbook
function init(file, callback) {
	f = file;
	ws = undefined;
	wb = new ExcelJS.Workbook();
	trackWorkbookIO(wb.xlsx.readFile(f))
		.then(() => {
			let worksheets = [];
			wb.worksheets.forEach(v => {
				worksheets.push(v.name);
			})
			callback(worksheets);
		})
		.catch(() => {
			wb = undefined;
			ws = undefined;
			callback();
		})
}

// read and extract persons
function read(clss) {
	ws = wb.getWorksheet(clss);

	// check file
	if (ws.getCell('A1').value !== 'repetierer') return;

	// loop
	let persons = [];
	for (let i = 0; i < 25; i++) {
		let name = ws.getCell('A' + (i + 6));

		if (!name.value) break;

		let grades = countGrades(i)
        let joker = Number(ws.getCell('H' + (i + 6)).value || 0);
        if (grades < 6)
			persons.push({
				id: i,
				name: name.value,
				grades: grades,
                joker: joker
			})
	}

	if (persons.length === 0) return;

	return persons;

	function countGrades(i) {
		let n = 0;
		[1,2,3,4,5,6].map(x => {
			if (ws.getCell(i + 6, x + 1).value) n++;
		});
		return n;
	}
}

function read_editor_persons(clss) {
	const worksheet = wb.getWorksheet(clss);
	if (!worksheet || worksheet.getCell('A1').value !== 'repetierer') return;

	const persons = [];
	for (let row = 6; row <= 30; row++) {
		const name = worksheet.getCell('A' + row).value;
		if (!name) break;

		persons.push({
			id: row - 6,
			name: String(name),
			grades: countGradesForRow(worksheet, row),
			joker: Number(worksheet.getCell('H' + row).value || 0)
		});
	}

	return persons;
}

function read_grade_history(clss, personId) {
	if (!wb || !Number.isInteger(personId) || personId < 0 || personId > 24) return null;
	const worksheet = wb.getWorksheet(clss);
	if (!worksheet || worksheet.getCell('A1').value !== 'repetierer') return null;
	const row = personId + 6;
	const name = worksheet.getCell(row, 1).value;
	if (!name) return null;
	const grades = [];
	for (let index = 0; index < 6; index++) {
		const grade = worksheet.getCell(row, index + 2).value;
		if (grade === null || grade === undefined || grade === '') continue;
		grades.push({ grade: Number(grade), date: worksheet.getCell(row, index + 11).value || null, position: index + 1 });
	}
	return { studentId: personId, studentName: String(name), classId: clss, grades, homeworkGrades:homework.history(worksheet,row), weightedAverage:homework.weightedAverage(worksheet,row) };
}

function get_class_names() {
	return wb ? wb.worksheets.filter(sheet => sheet.getCell('A1').value === 'repetierer').map(sheet => sheet.name) : [];
}

function getHomeworkStatus() {
 if(!wb||!f)return {needsMigration:false,sheets:[],hasFile:false};
 const sheets=wb.worksheets.filter(s=>s.getCell('A1').value==='repetierer').map(homework.inspect);
 return {hasFile:true,needsMigration:sheets.some(s=>s.needsMigration),sheets,fingerprint:crypto.createHash('sha256').update(fs.readFileSync(f)).digest('hex')};
}
function read_homework(clss) {
 const sheet=wb?.getWorksheet(clss);if(!sheet||sheet.getCell('A1').value!=='repetierer')return [];
 return (read_editor_persons(clss)||[]).map(person=>({...person,homework:homework.history(sheet,person.id+6),weightedAverage:homework.weightedAverage(sheet,person.id+6)}));
}
function read_class_statistics() {
	return buildClassStatistics(wb);
}

function getFormattedDate() {
	const currentDate = new Date();
	return `${String(currentDate.getDate()).padStart(2, '0')}.${String(currentDate.getMonth() + 1).padStart(2, '0')}.${currentDate.getFullYear()}`;
}

function reloadAfterWrite(clss, callback, result) {
	init(f, (a) => {
		if (a) {
			callback(read(clss), result);
		} else {
			callback(undefined, Object.assign({}, result, { success: false, reason: 'reload-failed' }));
		}
	});
}

function getFileLockStatus(filePath) {
	const targetPath = filePath || f;
	const ownerLockPath = getExistingOwnerLockPath(targetPath);
	if (ownerLockPath) {
		return {
			locked: true,
			error: `Excel lock file exists: ${path.basename(ownerLockPath)}`,
			code: 'EXCEL_OWNER_LOCK'
		};
	}

	if (process.platform === 'win32') {
		const windowsLockStatus = getWindowsFileLockStatus(targetPath);
		if (windowsLockStatus) return windowsLockStatus;
	}

	try {
		const handle = fs.openSync(targetPath, 'r+');
		fs.closeSync(handle);
		return { locked: false };
	} catch (error) {
		return {
			locked: true,
			error: error && error.message ? error.message : String(error),
			code: error && error.code
		};
	}
}

function getExistingOwnerLockPath(targetPath) {
	const directory = path.dirname(targetPath);
	const basename = path.basename(targetPath);
	const candidates = [
		path.join(directory, `~$${basename}`),
		path.join(directory, `~$${basename.slice(2)}`)
	];

	return candidates.find(candidate => fs.existsSync(candidate));
}

function getWindowsFileLockStatus(targetPath) {
	const script = [
		'$targetPath = $env:REPETIERER_LOCK_CHECK_PATH',
		'$ErrorActionPreference = "Stop"',
		'$stream = $null',
		'try {',
		'  $stream = [System.IO.File]::Open($targetPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)',
		'  exit 0',
		'} catch [System.IO.IOException] {',
		'  [Console]::Error.WriteLine($_.Exception.Message)',
		'  exit 2',
		'} catch {',
		'  [Console]::Error.WriteLine($_.Exception.Message)',
		'  exit 3',
		'} finally {',
		'  if ($stream) { $stream.Close() }',
		'}'
	].join('; ');
	const encodedScript = Buffer.from(script, 'utf16le').toString('base64');

	const result = spawnSync('powershell.exe', [
		'-NoProfile',
		'-NonInteractive',
		'-ExecutionPolicy',
		'Bypass',
		'-EncodedCommand',
		encodedScript
	], {
		encoding: 'utf8',
		env: Object.assign({}, process.env, { REPETIERER_LOCK_CHECK_PATH: targetPath }),
		windowsHide: true
	});

	if (result.error) return null;
	if (result.status === 0) return { locked: false };

	return {
		locked: true,
		error: (result.stderr || result.stdout || 'File is locked').trim(),
		code: result.status === 2 ? 'EXCEL_EXCLUSIVE_LOCK' : 'EXCEL_LOCK_CHECK_FAILED'
	};
}

function writeWorkbook(clss, callback, result) {
	wb.calcProperties.fullCalcOnLoad=true;
	const lockStatus = getFileLockStatus(f);
	if (lockStatus.locked) {
		callback(undefined, Object.assign({}, result, {
			success: false,
			reason: 'excel-locked',
			error: lockStatus.error
		}));
		return;
	}

	trackWorkbookIO(wb.xlsx.writeFile(f))
		.then(() => reloadAfterWrite(clss, callback, Object.assign({}, result, { success: true })))
		.catch(error => {
			const failedResult = Object.assign({}, result, {
				success: false,
				reason: 'excel-write-failed',
				error: error && error.message ? error.message : String(error)
			});

			init(f, () => callback(undefined, failedResult));
		});
}

function getJokerMigrationStatus() {
	const status = {
		needsMigration: false,
		emptyCells: 0,
		usedJokerCells: 0,
		sheets: []
	};

	if (!wb) return status;

	wb.worksheets.forEach(worksheet => {
		if (!worksheet || worksheet.getCell('A1').value !== 'repetierer') return;
		const sheetStatus = {
			name: worksheet.name,
			emptyCells: 0,
			usedJokerCells: 0
		};

		for (let row = 6; row <= 30; row++) {
			if (!worksheet.getCell('A' + row).value) break;
			const value = worksheet.getCell('H' + row).value;
			if (value === null || value === undefined || value === '') {
				sheetStatus.emptyCells++;
			} else if (Number(value) === 1) {
				sheetStatus.usedJokerCells++;
			}
		}

		if (sheetStatus.emptyCells > 0 || sheetStatus.usedJokerCells > 0) {
			status.sheets.push(sheetStatus);
			status.emptyCells += sheetStatus.emptyCells;
			status.usedJokerCells += sheetStatus.usedJokerCells;
		}
	});

	status.needsMigration = status.emptyCells > 0;
	return status;
}

function migrate_jokers(callback) {
	const lockStatus = getFileLockStatus(f);
	if (lockStatus.locked) {
		callback({ success: false, reason: 'excel-locked', error: lockStatus.error });
		return;
	}

	let migratedCells = 0;
	wb.worksheets.forEach(worksheet => {
		if (!worksheet || worksheet.getCell('A1').value !== 'repetierer') return;

		for (let row = 6; row <= 30; row++) {
			if (!worksheet.getCell('A' + row).value) break;
			const jokerCell = worksheet.getCell('H' + row);
			const value = jokerCell.value;

			if (value === null || value === undefined || value === '') {
				jokerCell.value = 1;
				migratedCells++;
			} else if (Number(value) === 1) {
				jokerCell.value = 0;
				migratedCells++;
			}
		}
	});

	trackWorkbookIO(wb.xlsx.writeFile(f))
		.then(() => init(f, worksheets => callback({ success: !!worksheets, worksheets: worksheets, migratedCells: migratedCells })))
		.catch(error => {
			callback({
				success: false,
				reason: 'excel-write-failed',
				error: error && error.message ? error.message : String(error)
			});
		});
}

function award_extra_jokers_after_three(callback,className) {
	if (!wb || !f) {
		callback({ success: false, reason: 'no-file-selected', updatedPersons: 0 });
		return;
	}

	let updatedPersons = 0;
	wb.worksheets.forEach(worksheet => {
		if (!worksheet || worksheet.getCell('A1').value !== 'repetierer' || (className && worksheet.name!==className)) return;

		for (let row = 6; row <= 30; row++) {
			if (!worksheet.getCell('A' + row).value) break;
			if (countGradesForRow(worksheet, row) < 3) continue;

			const jokerCell = worksheet.getCell('H' + row);
			jokerCell.value = Number(jokerCell.value || 0) + 1;
			updatedPersons++;
		}
	});

	if (updatedPersons === 0) {
		callback({
			success: true,
			updatedPersons: 0,
			worksheets: wb.worksheets.map(worksheet => worksheet.name)
		});
		return;
	}

	const lockStatus = getFileLockStatus(f);
	if (lockStatus.locked) {
		callback({ success: false, reason: 'excel-locked', error: lockStatus.error, updatedPersons: 0 });
		return;
	}

	trackWorkbookIO(wb.xlsx.writeFile(f))
		.then(() => init(f, worksheets => callback({ success: !!worksheets, worksheets: worksheets, updatedPersons: updatedPersons })))
		.catch(error => {
			callback({
				success: false,
				reason: 'excel-write-failed',
				updatedPersons: updatedPersons,
				error: error && error.message ? error.message : String(error)
			});
		});
}

// write grade to file
function write_grade(clss, person, grade, callback, awardExtraJoker) {

	// check file
	if (ws.getCell('A1').value !== 'repetierer') {
		callback(undefined, { success: false, reason: 'invalid-file' });
		return;
	}

	const lockStatus = getFileLockStatus(f);
	if (lockStatus.locked) {
		callback(undefined, { success: false, reason: 'excel-locked', error: lockStatus.error });
		return;
	}

	ws.getCell(person.id + 6, person.grades + 2).value = grade;
	ws.getCell(person.id + 6, person.grades + 11).value = getFormattedDate();
	if (awardExtraJoker) {
		const jokerCell = ws.getCell('H' + (person.id + 6));
		jokerCell.value = Number(jokerCell.value || 0) + 1;
	}
	homework.refreshFormulas(ws);
	writeWorkbook(clss, callback, { type: 'grade' });
}
function write_joker(clss, person, callback) {

	// check file
	if (ws.getCell('A1').value !== 'repetierer') {
		callback(undefined, { success: false, reason: 'invalid-file' });
		return;
	}

	const lockStatus = getFileLockStatus(f);
	if (lockStatus.locked) {
		callback(undefined, { success: false, reason: 'excel-locked', error: lockStatus.error });
		return;
	}

	const jokerCell = ws.getCell('H' + (person.id + 6));
	const remainingJokers = Number(jokerCell.value || 0);
	if (remainingJokers <= 0) {
		callback(undefined, { success: false, reason: 'joker-already-used' });
		return;
	}
	jokerCell.value = remainingJokers - 1;

	jokerDates.append(ws, person.id + 6, getFormattedDate());
	writeWorkbook(clss, callback, { type: 'joker' });
}

function edit_persons(clss, editorPersons, callback) {
	const worksheet = wb.getWorksheet(clss);
	if (!worksheet || worksheet.getCell('A1').value !== 'repetierer') {
		callback(undefined, { success: false, reason: 'invalid-file' });
		return;
	}

	const lockStatus = getFileLockStatus(f);
	if (lockStatus.locked) {
		callback(undefined, { success: false, reason: 'excel-locked', error: lockStatus.error });
		return;
	}

	const existingRows = new Map();
	for (let row = 6; row <= 30; row++) {
		if (!worksheet.getCell('A' + row).value) break;
		existingRows.set(row - 6, copyRowValues(worksheet, row));
	}

	const normalizedPersons = (editorPersons || [])
		.map(person => ({
			id: person.id === null || person.id === undefined ? null : Number(person.id),
			name: String(person.name || '').trim(),
			joker: Number(person.joker)
		}));

	const hasInvalidPerson = normalizedPersons.some(person =>
		!person.name ||
		!Number.isInteger(person.joker) ||
		person.joker < 0
	);
	if (hasInvalidPerson) {
		callback(undefined, { success: false, reason: 'invalid-editor-data' });
		return;
	}

	if (normalizedPersons.length > 25) {
		callback(undefined, { success: false, reason: 'too-many-persons' });
		return;
	}

	for (let row = 6; row <= 30; row++) {
		clearRosterRow(worksheet, row);
	}

	normalizedPersons.forEach((person, index) => {
		const targetRow = index + 6;
		const sourceValues = Number.isFinite(person.id) && existingRows.has(person.id) ? existingRows.get(person.id) : {};
		writeRowValues(worksheet, targetRow, sourceValues);
		worksheet.getCell('A' + targetRow).value = person.name;
		worksheet.getCell('H' + targetRow).value = person.joker;
	});

	homework.refreshFormulas(worksheet);
	writeWorkbook(clss, callback, { type: 'edit-persons' });
}

function apply_entries(clss, entries, callback) {
	if (!entries || entries.length === 0) {
		callback(read(clss), { success: true, applied: [] });
		return;
	}

	const lockStatus = getFileLockStatus(f);
	if (lockStatus.locked) {
		callback(undefined, {
			success: false,
			reason: 'excel-locked',
			error: lockStatus.error,
			applied: []
		});
		return;
	}

	const applied = [];
	const originalModel = structuredClone(wb.model);
	try { entries.forEach(entry => {
		const entryWorksheet = wb.getWorksheet(entry.className || clss);
		if (!entryWorksheet || entryWorksheet.getCell('A1').value !== 'repetierer') return;

		const row = Number(entry.personId) + 6;
		if (!Number.isFinite(row)) return;

		if (entry.type === 'homework') {
			if(String(entryWorksheet.getCell(row,1).value)!==entry.personName)throw new Error('Die Schülerzeile wurde verändert. Bitte die ausstehende Änderung prüfen.');
			homework.append(entryWorksheet,row,entry);applied.push(entry.id);
		}
		if (entry.type === 'grade') {
			const gradeIndex = countGradesForRow(entryWorksheet, row);
			if (gradeIndex >= 6) return;
			entryWorksheet.getCell(row, gradeIndex + 2).value = entry.grade;
			entryWorksheet.getCell(row, gradeIndex + 11).value = entry.date || getFormattedDate();
			if (entry.awardExtraJoker && gradeIndex < 3 && gradeIndex + 1 >= 3) {
				const jokerCell = entryWorksheet.getCell('H' + row);
				jokerCell.value = Number(jokerCell.value || 0) + 1;
			}
			applied.push(entry.id);
		}

		if (entry.type === 'joker') {
			const jokerCell = entryWorksheet.getCell('H' + row);
			const remainingJokers = Number(jokerCell.value || 0);
			if (remainingJokers <= 0) return;
			jokerCell.value = remainingJokers - 1;
			jokerDates.append(entryWorksheet, row, entry.date || getFormattedDate());
			applied.push(entry.id);
		}
	});
	for(const sheet of wb.worksheets) if(sheet.getCell('A1').value==='repetierer')homework.refreshFormulas(sheet);
	} catch(error) {wb.model=originalModel;ws=wb.getWorksheet(clss);callback(undefined,{success:false,reason:'invalid-entry',error:error.message,applied:[]});return;}

	if (applied.length === 0) {
		callback(read(clss), { success: true, applied: [] });
		return;
	}

	writeWorkbook(clss, callback, { type: 'pending-entries', applied: applied });

	function countGradesForRow(entryWorksheet, row) {
		let n = 0;
		[1,2,3,4,5,6].map(x => {
			if (entryWorksheet.getCell(row, x + 1).value) n++;
		});
		return n;
	}
}

function undo_entry(clss, entry, callback) {
	const entryWorksheet = wb.getWorksheet(entry.className || clss);
	if (!entryWorksheet || entryWorksheet.getCell('A1').value !== 'repetierer') {
		callback(undefined, { success: false, reason: 'invalid-file' });
		return;
	}

	const lockStatus = getFileLockStatus(f);
	if (lockStatus.locked) {
		callback(undefined, { success: false, reason: 'excel-locked', error: lockStatus.error });
		return;
	}

	const row = Number(entry.personId) + 6;
	if (!Number.isFinite(row) || row < 6 || row > 30) {
		callback(undefined, { success: false, reason: 'invalid-person' });
		return;
	}

	if (entry.type === 'homework') {
		const before=structuredClone(wb.model);
		try {
			if(String(entryWorksheet.getCell(row,1).value)!==entry.personName)throw new Error('Die Schülerzeile wurde verändert.');
			homework.undo(entryWorksheet,row,entry);
		} catch(error) {wb.model=before;ws=wb.getWorksheet(clss);callback(undefined,{success:false,reason:'entry-mismatch',error:error.message});return;}
		writeWorkbook(clss,callback,{type:'undo-homework'});return;
	}
	if (entry.type === 'grade') {
		const gradeCount = countGradesForRow(entryWorksheet, row);
		if (gradeCount <= 0) {
			callback(undefined, { success: false, reason: 'grade-not-found' });
			return;
		}

		const gradeCell = entryWorksheet.getCell(row, gradeCount + 1);
		if (!sameCellValue(gradeCell.value, entry.grade)) {
			callback(undefined, { success: false, reason: 'grade-mismatch' });
			return;
		}

		gradeCell.value = null;
		entryWorksheet.getCell(row, gradeCount + 10).value = null;
		if (entry.awardExtraJoker) {
			const jokerCell = entryWorksheet.getCell('H' + row);
			jokerCell.value = Math.max(0, Number(jokerCell.value || 0) - 1);
		}

		homework.refreshFormulas(entryWorksheet);
		writeWorkbook(clss, callback, { type: 'undo-grade' });
		return;
	}

	if (entry.type === 'joker') {
		const jokerCell = entryWorksheet.getCell('H' + row);
		jokerCell.value = Number(jokerCell.value || 0) + 1;
		jokerDates.remove(entryWorksheet, row, entry.date);

		writeWorkbook(clss, callback, { type: 'undo-joker' });
		return;
	}

	callback(undefined, { success: false, reason: 'unsupported-entry-type' });
}

function sameCellValue(a, b) {
	return String(a === null || a === undefined ? '' : a).trim() === String(b === null || b === undefined ? '' : b).trim();
}

function countGradesForRow(worksheet, row) {
	let n = 0;
	[1,2,3,4,5,6].map(x => {
		if (worksheet.getCell(row, x + 1).value) n++;
	});
	return n;
}

function copyRowValues(worksheet, row) {
	const values = {};
	for (let column = 1; column <= Math.max(17, worksheet.columnCount); column++) {
		values[column] = worksheet.getCell(row, column).value;
	}
	return values;
}

function writeRowValues(worksheet, row, values) {
	for (let column = 1; column <= Math.max(17, worksheet.columnCount); column++) {
		worksheet.getCell(row, column).value = Object.prototype.hasOwnProperty.call(values, column) ? values[column] : null;
	}
}

function clearRosterRow(worksheet, row) {
	for (let column = 1; column <= Math.max(17, worksheet.columnCount); column++) {
		worksheet.getCell(row, column).value = null;
	}
}
function getJokerDateMigrationStatus() {
 if(!wb || !f) return {needsMigration:false,sheets:[]};
 try {
  const sheets=wb.worksheets.filter(sheet=>sheet.getCell('A1').value==='repetierer').map(jokerDates.inspect);
  return {needsMigration:sheets.some(sheet=>sheet.needsMigration),sheets, fingerprint:crypto.createHash('sha256').update(fs.readFileSync(f)).digest('hex')};
 } catch(error) { return {needsMigration:true,sheets:[],error:error.message}; }
}
async function migrate_joker_dates(fingerprint, callback) {
 let backupPath, tempPath;
 const target=f;
 try {
  if(!target || !wb) throw new Error('Keine Excel-Datei geladen.');
  const lock=getFileLockStatus(target);
  if(lock.locked) return callback({success:false,reason:'excel-locked',error:lock.error});
  const content=fs.readFileSync(target), digest=crypto.createHash('sha256').update(content).digest('hex');
  if(!fingerprint || fingerprint!==digest) return callback({success:false,reason:'file-changed'});
  const updated=new ExcelJS.Workbook(); await updated.xlsx.load(content);
  const sheets=updated.worksheets.filter(sheet=>sheet.getCell('A1').value==='repetierer');
  const plans=sheets.map(jokerDates.inspect).filter(plan=>plan.needsMigration);
  if(!plans.length) return callback({success:true,alreadyMigrated:true,worksheets:updated.worksheets.map(sheet=>sheet.name)});
  sheets.forEach(jokerDates.migrateWorksheet);
  backupPath=path.join(path.dirname(target),`${path.basename(target,path.extname(target))}.vor-joker-datum-${new Date().toISOString().replace(/[:.]/g,'-')}-${crypto.randomUUID().slice(0,8)}${path.extname(target)}`);
  fs.copyFileSync(target,backupPath,fs.constants.COPYFILE_EXCL);
  tempPath=path.join(path.dirname(target),`.joker-datum-${crypto.randomUUID()}.xlsx`);
  await updated.xlsx.writeFile(tempPath);
  const verification=new ExcelJS.Workbook();await verification.xlsx.readFile(tempPath);
  if(verification.worksheets.filter(sheet=>sheet.getCell('A1').value==='repetierer').some(sheet=>jokerDates.inspect(sheet).needsMigration)) throw new Error('Die erweiterten Spalten konnten nicht geprüft werden.');
  const current=crypto.createHash('sha256').update(fs.readFileSync(target)).digest('hex');
  if(current!==digest) return callback({success:false,reason:'file-changed',backupPath});
  const finalLock=getFileLockStatus(target);
  if(finalLock.locked) return callback({success:false,reason:'excel-locked',backupPath});
  fs.renameSync(tempPath,target);tempPath=undefined;
  init(target,worksheets=>callback({success:!!worksheets,worksheets,backupPath,migratedSheets:plans.length,dates:plans.reduce((sum,plan)=>sum+plan.dates,0)}));
 } catch(error) { callback({success:false,reason:'migration-failed',error:error.message,backupPath}); }
 finally { if(tempPath && fs.existsSync(tempPath)) fs.unlinkSync(tempPath); }
}

async function migrate_homework(fingerprint, callback) {
 let backupPath, tempPath;
 const target=f;
 try {
  if(!target || !wb) throw new Error('Keine Excel-Datei geladen.');
  const lock=getFileLockStatus(target);
  if(lock.locked) return callback({success:false,reason:'excel-locked',error:lock.error});
  const content=fs.readFileSync(target), digest=crypto.createHash('sha256').update(content).digest('hex');
  if(!fingerprint || fingerprint!==digest) return callback({success:false,reason:'file-changed'});
  const updated=new ExcelJS.Workbook(); await updated.xlsx.load(content);
  const sheets=updated.worksheets.filter(sheet=>sheet.getCell('A1').value==='repetierer');
  const plans=sheets.map(homework.inspect).filter(plan=>plan.needsMigration);
  if(!plans.length) return callback({success:true,alreadyMigrated:true,worksheets:updated.worksheets.map(sheet=>sheet.name)});
  sheets.forEach(homework.migrateWorksheet);
  backupPath=path.join(path.dirname(target),`${path.basename(target,path.extname(target))}.vor-hausaufgaben-${new Date().toISOString().replace(/[:.]/g,'-')}-${crypto.randomUUID().slice(0,8)}${path.extname(target)}`);
  fs.copyFileSync(target,backupPath,fs.constants.COPYFILE_EXCL);
  tempPath=path.join(path.dirname(target),`.hausaufgaben-${crypto.randomUUID()}.xlsx`);
  await updated.xlsx.writeFile(tempPath);
  const verification=new ExcelJS.Workbook();await verification.xlsx.readFile(tempPath);
  if(verification.worksheets.filter(sheet=>sheet.getCell('A1').value==='repetierer').some(sheet=>homework.inspect(sheet).needsMigration)) throw new Error('Die erweiterten Spalten konnten nicht geprüft werden.');
  const current=crypto.createHash('sha256').update(fs.readFileSync(target)).digest('hex');
  if(current!==digest) return callback({success:false,reason:'file-changed',backupPath});
  const finalLock=getFileLockStatus(target);
  if(finalLock.locked) return callback({success:false,reason:'excel-locked',backupPath});
  fs.renameSync(tempPath,target);tempPath=undefined;
  init(target,worksheets=>callback({success:!!worksheets,worksheets,backupPath,migratedSheets:plans.length,columns:26}));
 } catch(error) { callback({success:false,reason:'migration-failed',error:error.message,backupPath}); }
 finally { if(tempPath && fs.existsSync(tempPath)) fs.unlinkSync(tempPath); }
}

module.exports = {
	workbookRevision, adoptRestoredWorkbook,
 getHomeworkStatus,read_homework,migrate_homework:(...args)=>trackWorkbookIO(migrate_homework(...args)),
 getJokerDateMigrationStatus,
 migrate_joker_dates:(...args)=>trackWorkbookIO(migrate_joker_dates(...args)),
	init: init,
	read: read,
	read_editor_persons: read_editor_persons,
	read_grade_history: read_grade_history,
	get_class_names: get_class_names,
	read_class_statistics: read_class_statistics,
	write_grade: write_grade,
    write_joker: write_joker,
	edit_persons: edit_persons,
	apply_entries: apply_entries,
	undo_entry: undo_entry,
	getJokerMigrationStatus: getJokerMigrationStatus,
	migrate_jokers: migrate_jokers,
	award_extra_jokers_after_three: award_extra_jokers_after_three,
	getFileLockStatus: getFileLockStatus
}
