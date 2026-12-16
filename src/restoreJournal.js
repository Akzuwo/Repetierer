const homework = require('./homework');
const jokerDates = require('./jokerDates');

const empty = value => value == null || value === '';
const hasText = value => typeof value === 'string' && value.trim() !== '';

function matchesDate(value, date) {
	return (value instanceof Date ? jokerDates.dates(value)[0] : value) === date;
}

function jokerCell(sheet, row, minimum) {
	const cell = sheet.getCell(row, 8);
	if (cell.isMerged || !Number.isSafeInteger(cell.value) || cell.value < minimum) {
		throw new Error('Der Jokerbestand in Excel passt nicht zum Backup.');
	}
	return cell;
}

function checkGrade(sheet, row, entry, undo) {
	// Repetition grades occupy B–G in order, with their dates in K–P.
	let count = 0;
	for (let index = 0; index < 6; index++) {
		if (!empty(sheet.getCell(row, index + 2).value)) {
			if (index !== count) throw new Error('Die Notenreihe in Excel enthält eine Lücke.');
			count++;
		}
	}
	const grade = sheet.getCell(row, count + 1);
	const date = sheet.getCell(row, count + 10);
	if (!count || grade.isMerged || date.isMerged || !homework.validGrade(entry.grade) ||
		grade.value !== entry.grade || !matchesDate(date.value, entry.date)) {
		throw new Error('Die letzte Repetitionsnote oder ihr Datum stimmt nicht mit dem Backup überein.');
	}
	// Only the third repetition can grant a bonus. Older records may lack this flag.
	if ((entry.awardExtraJoker && count !== 3) || (undo && count === 3 && typeof entry.awardExtraJoker !== 'boolean')) {
		throw new Error('Der Zusatzjoker für die dritte Note lässt sich nicht eindeutig zuordnen.');
	}
	if (entry.awardExtraJoker) {
		const bonus = jokerCell(sheet, row, 1);
		if (undo) bonus.value -= 1;
	}
	if (undo) {
		grade.value = null;
		date.value = null;
	}
}

function checkJoker(sheet, row, entry, undo) {
	const counter = jokerCell(sheet, row, 0);
	const { columns } = jokerDates.layout(sheet);
	let lastDate;
	if (columns.length) {
		// remove() alone would also match an earlier date or clear multiple dates in a malformed cell.
		let gap = false;
		for (const [index, slot] of columns.entries()) {
			const cell = sheet.getCell(row, slot.column);
			const dates = jokerDates.dates(cell.value);
			if (slot.index !== index + 1 || cell.isMerged || dates.length > 1 || (gap && dates.length)) {
				throw new Error('Die Joker-Datumsspalten in Excel sind nicht eindeutig.');
			}
			if (dates.length) lastDate = dates[0];
			else gap = true;
		}
	} else {
		const cell = sheet.getCell(row, 17);
		if (cell.isMerged) throw new Error('Das Joker-Datum in Excel ist nicht eindeutig.');
		lastDate = jokerDates.dates(cell.value).at(-1);
	}
	if (lastDate !== entry.date || (undo && !jokerDates.remove(sheet, row, entry.date))) {
		throw new Error('Das letzte Joker-Datum stimmt nicht mit dem Backup überein.');
	}
	if (undo) counter.value += 1;
}

function checkHomework(sheet, row, entry, undo) {
	const history = homework.history(sheet, row);
	const last = history.at(-1);
	if (!hasText(entry.homeworkId) || last?.id !== entry.homeworkId ||
		history.filter(item => item.id === entry.homeworkId).length !== 1 ||
		last.grade !== entry.grade || last.weight !== entry.weight ||
		last.awardExtraJoker !== entry.awardExtraJoker || !matchesDate(last.date, entry.date) ||
		['grade', 'date', 'weight', 'meta'].some(key => sheet.getCell(row, last.columns[key]).isMerged)) {
		throw new Error('Der letzte Hausaufgabeneintrag stimmt nicht mit dem Backup überein.');
	}
	if (entry.awardExtraJoker) jokerCell(sheet, row, 1);
	if (undo) homework.undo(sheet, row, entry);
}

// Operate only on a private copy. On any mismatch the caller discards the whole workbook.
function rewindWorkbook(workbook, target, laterEntries) {
	const ids = new Set();
	const changedGrades = new Set();
	const entries = [target, ...laterEntries];
	for (let index = entries.length - 1; index >= 0; index--) {
		const entry = entries[index];
		const undo = index > 0; // Verify the selected entry after reversing the tail, without removing it.
		if (!hasText(entry?.id) || ids.has(entry.id)) {
			throw new Error('Der Backup-Eintrag ist unvollständig oder nicht eindeutig.');
		}
		if (entry.type !== 'participation' && (entry.excelWriteSucceeded === false ||
			!hasText(entry.date) || !/^\d{2}\.\d{2}\.\d{4}$/.test(entry.date))) {
			throw new Error('Der Excel-Eintrag ist unvollständig oder wurde nicht bestätigt.');
		}
		ids.add(entry.id);
		const sheet = hasText(entry.className) && workbook.getWorksheet(entry.className);
		if (!sheet || sheet.getCell('A1').value !== 'repetierer') {
			throw new Error('Das Klassenblatt aus dem Backup fehlt oder wurde verändert.');
		}
		if (!Number.isInteger(entry.personId) || entry.personId < 0 || entry.personId > 24 ||
			!hasText(entry.personName) || sheet.getCell(entry.personId + 6, 1).value !== entry.personName) {
			throw new Error('Die Schülerzeile in Excel stimmt nicht mit dem Backup überein.');
		}
		const row = entry.personId + 6;
		switch (entry.type) {
			case 'participation':
				// Session points can mark a point in time but are never written to Excel.
				if (undo || !Number.isInteger(entry.points) || entry.points < 1 || entry.points > 6) {
					throw new Error('Der Mitarbeitseintrag ist kein gültiger Wiederherstellungspunkt.');
				}
				break;
			case 'grade':
				checkGrade(sheet, row, entry, undo);
				if (undo) changedGrades.add(sheet);
				break;
			case 'joker':
				checkJoker(sheet, row, entry, undo);
				break;
			case 'homework':
				checkHomework(sheet, row, entry, undo);
				break;
			default:
				throw new Error('Diese Art von Backup-Eintrag kann nicht wiederhergestellt werden.');
		}
	}
	for (const sheet of changedGrades) homework.refreshFormulas(sheet);
	workbook.calcProperties.fullCalcOnLoad = true;
}

module.exports = { rewindWorkbook };
