const test = require('node:test');
const assert = require('node:assert/strict');
const Excel = require('exceljs');
const homework = require('../src/homework');
const jokerDates = require('../src/jokerDates');
const { rewindWorkbook } = require('../src/restoreJournal');

const student = { className: '3a', personId: 0, personName: 'Anna', excelWriteSucceeded: true };
const target = { ...student, id: 'start', type: 'grade', grade: 4, date: '01.12.2026', awardExtraJoker: false };
const next = { ...target, id: 'next', grade: 5, date: '02.12.2026' };
const joker = { ...student, id: 'joker', type: 'joker', date: '04.12.2026' };
const presentation = {
	...student, id: 'backup-id', type: 'homework', homeworkId: 'stable-id', date: '05.12.2026',
	grade: 5.5, weight: 1.2, awardExtraJoker: true
};

function createClass(book, name) {
	const sheet = book.addWorksheet(name);
	sheet.getCell('A1').value = 'repetierer';
	sheet.getCell('A6').value = 'Anna';
	sheet.getCell('H6').value = 1;
	return sheet;
}

function fixture() {
	const book = new Excel.Workbook();
	const sheet = createClass(book, '3a');
	sheet.getCell('B6').value = target.grade;
	sheet.getCell('K6').value = target.date;
	sheet.getCell('C6').value = next.grade;
	sheet.getCell('L6').value = next.date;
	return { book, sheet };
}

test('rewinds later entries across classes in reverse order and preserves the selected grade', async () => {
	const { book, sheet } = fixture();
	const third = { ...target, id: 'third', grade: 6, date: '03.12.2026', awardExtraJoker: true };
	sheet.getCell('D6').value = third.grade;
	sheet.getCell('M6').value = third.date;
	sheet.getCell('H6').value = 0; // The bonus from the third grade was spent.
	sheet.getCell('R6').value = 'Eigene Notiz';
	jokerDates.migrateWorksheet(sheet);
	jokerDates.append(sheet, 6, joker.date);
	homework.migrateWorksheet(sheet);
	const second = createClass(book, '3b');
	homework.migrateWorksheet(second);
	const other = { ...presentation, className: '3b' };
	homework.append(second, 6, other);
	book.addWorksheet('Notizen').getCell('B6').value = 'Behalten';
	const later = [next, third, joker, other];
	rewindWorkbook(book, target, later);
	assert.deepEqual(later, [next, third, joker, other]);

	const saved = new Excel.Workbook();
	await saved.xlsx.load(await book.xlsx.writeBuffer());
	const first = saved.getWorksheet('3a');
	assert.equal(first.getCell('B6').value, target.grade);
	assert.equal(first.getCell('K6').value, target.date);
	for (const address of ['C6', 'D6', 'L6', 'M6']) assert.equal(first.getCell(address).value, null);
	assert.equal(first.getCell('H6').value, 0);
	assert.equal(first.getCell(6, jokerDates.layout(first).columns[0].column).value, null);
	assert.equal(first.getCell(6, homework.layout(first).average.column).result, target.grade);
	assert.equal(first.getCell('R6').value, 'Eigene Notiz');
	assert.equal(saved.getWorksheet('Notizen').getCell('B6').value, 'Behalten');
	assert.equal(saved.getWorksheet('3b').getCell('H6').value, 1);
	assert.deepEqual(homework.history(saved.getWorksheet('3b'), 6), []);
});

test('keeps the selected Joker and removes one later use on the same day in either date layout', () => {
	for (const migrated of [true, false]) {
		const { book, sheet } = fixture();
		sheet.getCell('Q6').value = joker.date;
		if (migrated) jokerDates.migrateWorksheet(sheet);
		jokerDates.append(sheet, 6, joker.date);
		sheet.getCell('H6').value = 0;
		rewindWorkbook(book, joker, [{ ...joker, id: 'again' }]);
		assert.equal(sheet.getCell('Q6').value, joker.date);
		assert.equal(sheet.getCell('R6').value, null);
		assert.equal(sheet.getCell('H6').value, 1);
	}
});

test('keeps the selected homework entry with stable ID, date, weight and bonus', () => {
	const { book, sheet } = fixture();
	homework.migrateWorksheet(sheet);
	homework.append(sheet, 6, presentation);
	const before = homework.history(sheet, 6);
	const later = { ...presentation, id: 'later', homeworkId: 'next-id', grade: 4, weight: 2 };
	homework.append(sheet, 6, later);
	rewindWorkbook(book, presentation, [later]);
	assert.deepEqual(homework.history(sheet, 6), before);
	assert.equal(sheet.getCell('H6').value, 2);
});

test('a participation target needs matching student and points, but no Excel grade or date', () => {
	const points = { id: 'points', className: '3a', personId: 0, personName: 'Anna', type: 'participation', points: 5 };
	const { book, sheet } = fixture();
	rewindWorkbook(book, points, [next]);
	assert.equal(sheet.getCell('B6').value, target.grade);
	assert.equal(sheet.getCell('C6').value, null);
	assert.equal(sheet.getCell('L6').value, null);
	assert.equal(sheet.getCell('H6').value, 1);
	for (const invalid of [0, 7, 2.5, '5', undefined]) {
		assert.throws(() => rewindWorkbook(book, { ...points, points: invalid }, []), /Mitarbeitseintrag/);
	}
	assert.throws(() => rewindWorkbook(book, { ...points, className: '3b' }, []), /Klassenblatt/);
	assert.throws(() => rewindWorkbook(book, { ...points, personName: 'Max' }, []), /Schülerzeile/);
	assert.throws(() => rewindWorkbook(book, target, [points]), /Mitarbeitseintrag/);
});

test('refuses ambiguous entries, unknown classes, roster changes and mismatching dates or grades', () => {
	for (const invalid of [
		{ id: target.id }, { id: '' }, { type: 'other' }, { className: '3b' }, { personName: 'Max' },
		{ personId: 25 }, { personId: '0' }, { grade: 4 }, { date: target.date }, { excelWriteSucceeded: false },
		{ awardExtraJoker: true }
	]) {
		assert.throws(() => rewindWorkbook(fixture().book, target, [{ ...next, ...invalid }]), /Backup|Klassenblatt|Schülerzeile|Zusatzjoker|Excel-Eintrag/);
	}
	assert.throws(() => rewindWorkbook(fixture().book, { ...target, grade: 2 }, [next]), /Repetitionsnote/);
	const { book, sheet } = fixture();
	sheet.getCell('B6').value = null;
	assert.throws(() => rewindWorkbook(book, target, [next]), /Lücke/);
});

test('does not remove a Joker from the middle of the history or guess a missing bonus', () => {
	const { book, sheet } = fixture();
	sheet.getCell('Q6').value = joker.date + '; 06.12.2026';
	assert.throws(() => rewindWorkbook(book, next, [joker]), /Joker-Datum/);
	sheet.getCell('D6').value = 4;
	sheet.getCell('M6').value = joker.date;
	sheet.getCell('H6').value = 0;
	const third = { ...target, id: 'third', date: joker.date, awardExtraJoker: true };
	assert.throws(() => rewindWorkbook(book, next, [third]), /Jokerbestand/);
	assert.throws(() => rewindWorkbook(book, next, [{ ...third, awardExtraJoker: undefined }]), /Zusatzjoker/);
});

test('rejects changes to homework identity, grade, weight, date and bonus', () => {
	const { book, sheet } = fixture();
	homework.migrateWorksheet(sheet);
	homework.append(sheet, 6, presentation);
	for (const invalid of [
		{ homeworkId: 'different' }, { grade: 6 }, { weight: 2 }, { date: joker.date }, { awardExtraJoker: false }
	]) {
		assert.throws(() => rewindWorkbook(book, next, [{ ...presentation, ...invalid }]), /Hausaufgabeneintrag/);
	}
});
