const { app, BrowserWindow, session } = require('electron');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

if (!app) {
	const env = { ...process.env };
	delete env.ELECTRON_RUN_AS_NODE;
	const run = require('node:child_process').spawnSync(require('electron'), [__filename], {
		env, stdio: 'inherit', windowsHide: true, timeout: 90000
	});
	if (run.error) console.error(run.error);
	process.exit(run.status ?? 1);
}

const profile = fs.mkdtempSync(path.join(os.tmpdir(), 'repetierer-backup-ui-'));
app.setPath('userData', profile);
const ExcelJS = require('exceljs');
const storage = require('../src/storage');
const sessionPath = storage.getPaths().teachingSessionsPath;
const store = require('../src/teachingSessions').createTeachingSessionStore(sessionPath);
const filePath = path.join(profile, 'Test.xlsx');
const safetyCopies = () => fs.readdirSync(profile).filter(name => /^Test\.vor-wiederherstellung-.*\.xlsx$/i.test(name));
const pause = ms => new Promise(resolve => setTimeout(resolve, ms));
let win;
const evaluate = code => require('./isolated-renderer.cjs').evaluate(win,code, true);
async function until(code, ready = () => true) {
	for (let i = 0; i < 250; i++) {
		if (await evaluate(code) && ready()) return;
		await pause(50);
	}
	throw new Error('Timeout: ' + code + ' ' + await evaluate('JSON.stringify(window.notify?.getActive())'));
}

async function click(selector, button = 'left') {
	const point = await evaluate(`(() => {
		const element = document.querySelector(${JSON.stringify(selector)});
		if (!element?.checkVisibility()) return null;
		const r = element.getBoundingClientRect();
		const x = Math.round(r.x + r.width / 2), y = Math.round(r.y + r.height / 2);
		return element.contains(document.elementFromPoint(x, y)) ? {x, y} : null;
	})()`);
	assert.ok(point, 'Visible and clickable: ' + selector);
	win.webContents.sendInputEvent({ type: 'mouseMove', ...point });
	for (const type of ['mouseDown', 'mouseUp']) win.webContents.sendInputEvent({ type, button, clickCount: 1, ...point });
	await pause(90);
}

async function key(keyCode, modifiers = []) {
	win.webContents.sendInputEvent({ type: 'keyDown', keyCode, modifiers });
	if (keyCode === 'Enter') win.webContents.sendInputEvent({ type: 'char', keyCode: '\r' });
	win.webContents.sendInputEvent({ type: 'keyUp', keyCode, modifiers });
	await pause(100);
}

async function fixture() {
	const book = new ExcelJS.Workbook();
	const sheet = book.addWorksheet('Test');
	sheet.getCell('A1').value = 'repetierer';
	sheet.getCell('A6').value = 'Anna';
	sheet.getCell('H6').value = 1;
	require('../src/jokerDates').migrateWorksheet(sheet);
	const entries = [5, 4].map((grade, index) => {
		const date = `0${index + 1}.12.2026`;
		sheet.getCell(6, index + 2).value = grade;
		sheet.getCell(6, index + 11).value = date;
		return {
			id: 'grade-' + index, createdAt: `2026-12-0${index + 1}T09:00:00.000Z`, filePath,
			type: 'grade', grade, date, excelWriteSucceeded: true, awardExtraJoker: false,
			className: 'Test', personId: 0, personName: 'Anna'
		};
	});
	await book.xlsx.writeFile(filePath);
	storage.saveExcelFilePath(filePath);
	storage.saveLastShownUpdateVersion(app.getVersion());
	fs.writeFileSync(storage.getPaths().backupPath, JSON.stringify({ entries, pendingExcelEntries: [] }));

	const { session } = store.startSession('Test', [{ id: 0, name: 'Anna' }], [], filePath);
	for (const points of [3, 6]) assert.ok(store.addParticipation(session.id, 0, points).success);
	const { session: ended } = store.endSession(session.id);
	ended.date = ended.startedAt = '2026-12-01T10:00:00.000Z';
	ended.participationEntries[0].timestamp = '2026-12-01T10:05:00.000Z';
	ended.participationEntries[1].timestamp = '2026-12-01T10:10:00.000Z';
	ended.endedAt = '2026-12-01T10:45:00.000Z';
	fs.writeFileSync(sessionPath, JSON.stringify({ sessions: [ended] }));
	return ended;
}

function checkPoints(ended, points) {
	const sessions = store.readData().sessions;
	assert.equal(sessions.length, 1);
	assert.equal(sessions[0].id, ended.id);
	assert.equal(sessions[0].endedAt, ended.endedAt);
	assert.deepEqual(sessions[0].presentStudents, ended.presentStudents);
	assert.deepEqual(sessions[0].participationEntries.filter(entry => !entry.undone).map(entry => entry.points), points);
	const [summary] = store.getParticipationSummary('Test');
	assert.equal(summary.visitedSessions, 1);
	assert.equal(summary.ratingCount, points.length);
	assert.equal(summary.averagePoints, points.length ? points.reduce((sum, value) => sum + value, 0) / points.length : null);
}

app.whenReady().then(async () => {
	session.defaultSession.webRequest.onBeforeRequest((details, callback) => callback({ cancel: /^https?:/.test(details.url) }));
	const ended = await fixture();
	const original = fs.readFileSync(filePath);
	require('../src/mainProcess');
	const errors = [];
	win = new BrowserWindow({
		width: 1100, height: 800, frame: false, show: false,
		webPreferences: { ...require('./isolated-renderer.cjs').preferences('index'), offscreen: true }
	});
	win.webContents.on('console-message', event => {
		if (event.level === 'error' || event.level === 3) errors.push(event.message);
	});
	await win.loadFile(path.join(__dirname, '../public/index.html'));
	win.show();
	win.focus();
	win.webContents.focus();
	await until(`document.querySelector('#class-list button')?.textContent === 'Test'`);
	await pause(500);
	await click('#drawer-toggle');
	await until(`document.querySelector('#drawer.drawer-open:not([data-motion-state])') !== null`);
	await click('#drawer-protocol-view-btn');
	await until(`!document.querySelector('#drawer-content').dataset.viewMotion && document.querySelector('#backup-btn').checkVisibility()`);
	await click('#backup-btn');
	await until(`document.querySelectorAll('#backup-modal.modal-open .backup-item').length === 4`);
	await pause(500);

	const target = '#backup-list .backup-item:last-child';
	const participation = '.backup-item[data-type="participation"]';
	const menuOpen = `document.querySelector('#backup-restore-menu #backup-restore-btn')?.checkVisibility()`;
	const questionOpen = `document.querySelector('#question-modal.modal-open') && document.activeElement.id === 'question-button1'`;
	const success = `!!document.querySelector('#notification-layer .notification-card[data-type="success"]')`;
	assert.equal(await evaluate(`document.querySelectorAll('${participation}').length`), 2);
	await click(participation, 'right');
	await until(menuOpen + ` && document.querySelector('#backup-restore-menu #backup-undo-points-btn')?.checkVisibility()`);
	await pause(300);
	if (process.env.REPETIERER_TEST_SCREENSHOTS) fs.writeFileSync(path.join(profile, 'points-menu.png'), (await win.webContents.capturePage()).toPNG());
	await click('#backup-undo-points-btn');
	await until(questionOpen);
	await pause(450);
	await click('#question-button2');
	await until(`${success} && document.querySelectorAll('#backup-modal.modal-open ${participation}').length === 1`);
	checkPoints(ended, [3]);
	assert.deepEqual(fs.readFileSync(filePath), original);
	assert.deepEqual(storage.getBackup().entries.map(entry => entry.id), ['grade-0', 'grade-1']);
	assert.deepEqual(safetyCopies(), []);
	const history = fs.readFileSync(storage.getPaths().backupPath);
	const sessionHistory = fs.readFileSync(sessionPath);
	await evaluate(`window.notify.clear(); document.querySelector('${target}').scrollIntoView({block:'nearest', behavior:'instant'})`);
	await pause(500);
	await click(target, 'right');
	await until(menuOpen);
	assert.ok(!await evaluate(`document.querySelector('#backup-undo-points-btn')?.checkVisibility()`));
	await pause(300);
	if (process.env.REPETIERER_TEST_SCREENSHOTS) fs.writeFileSync(path.join(profile, 'menu.png'), (await win.webContents.capturePage()).toPNG());
	await click('#backup-restore-btn');
	await until(questionOpen);
	await pause(450);
	if (process.env.REPETIERER_TEST_SCREENSHOTS) fs.writeFileSync(path.join(profile, 'question.png'), (await win.webContents.capturePage()).toPNG());
	await click('#question-button1');
	await until(`!document.querySelector('#question-modal').checkVisibility()`);
	assert.deepEqual(fs.readFileSync(filePath), original);
	assert.deepEqual(fs.readFileSync(storage.getPaths().backupPath), history);
	assert.deepEqual(fs.readFileSync(sessionPath), sessionHistory);
	assert.deepEqual(safetyCopies(), []);

	await evaluate(`document.querySelector('${target}').focus()`);
	await key('F10', ['shift']);
	await until(menuOpen + ` && document.activeElement.id === 'backup-restore-btn'`);
	await key('Enter');
	await until(questionOpen);
	await pause(450);
	await click('#question-button2');
	await until(`${success} && !document.querySelector('#backup-modal').checkVisibility()`,
		() => !fs.readFileSync(filePath).equals(original));
	checkPoints(ended, []);

	const restored = new ExcelJS.Workbook();
	await restored.xlsx.readFile(filePath);
	const sheet = restored.getWorksheet('Test');
	assert.deepEqual(['A6', 'B6', 'K6', 'C6', 'L6', 'H6'].map(cell => sheet.getCell(cell).value),
		['Anna', 5, '01.12.2026', null, null, 1]);
	assert.equal(safetyCopies().length, 1);
	assert.deepEqual(fs.readFileSync(path.join(profile, safetyCopies()[0])), original);
	assert.deepEqual(storage.getBackup().entries.map(entry => entry.id), ['grade-0']);
	assert.equal(require('../src/program').getClassPersons('Test')[0].grades, 1);
	assert.deepEqual(errors, []);
	console.log('BACKUP_RESTORE_UI_PASS', profile);
	win.destroy();
	app.quit();
}).catch(error => {
	console.error(error, profile);
	win?.destroy();
	app.exit(1);
});
