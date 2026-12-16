const { app, BrowserWindow, session, dialog } = require('electron');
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

const profile = fs.mkdtempSync(path.join(os.tmpdir(), 'repetierer-participation-ui-'));
app.setPath('userData', profile);
const Excel = require('exceljs');
const storage = require('../src/storage');
const sessions = require('../src/teachingSessions').createTeachingSessionStore(storage.getPaths().teachingSessionsPath);
const file = path.join(profile, 'Klasse.xlsx');
const pause = ms => new Promise(resolve => setTimeout(resolve, ms));
let win;
const evaluate = code => require('./isolated-renderer.cjs').evaluate(win,code, true);

async function until(code) {
	for (let i = 0; i < 220; i++) {
		const value = await evaluate(code);
		if (value) return value;
		await pause(50);
	}
	throw new Error('Timeout: ' + code + ' ' + await evaluate('JSON.stringify(window.notify?.getActive())'));
}

async function click(selector) {
	const point = await until(`(() => {
		const element = document.querySelector(${JSON.stringify(selector)});
		if (!element?.checkVisibility() || element.disabled) return null;
		const r = element.getBoundingClientRect();
		const x = Math.round(r.x + r.width / 2), y = Math.round(r.y + r.height / 2);
		return element.contains(document.elementFromPoint(x, y)) ? { x, y } : null;
	})()`);
	win.webContents.sendInputEvent({ type: 'mouseMove', ...point });
	for (const type of ['mouseDown', 'mouseUp']) win.webContents.sendInputEvent({ type, button: 'left', clickCount: 1, ...point });
	await pause(100);
}

async function fixture() {
	const book = new Excel.Workbook();
	const sheet = book.addWorksheet('Test');
	sheet.getCell('A1').value = 'repetierer';
	sheet.getCell('A6').value = 'Anna';
	sheet.getCell('H6').value = 1;
	require('../src/jokerDates').migrateWorksheet(sheet);
	await book.xlsx.writeFile(file);
	storage.saveExcelFilePath(file);
	storage.saveLastShownUpdateVersion(app.getVersion());
	const result = sessions.startSession('Test', [{ id: 0, name: 'Anna' }], [], file);
	assert.equal(result.success, true);
	return { id: result.session.id, original: fs.readFileSync(file) };
}

app.whenReady().then(async () => {
	session.defaultSession.webRequest.onBeforeRequest((details, callback) => callback({ cancel: /^https?:/.test(details.url) }));
	const { id, original } = await fixture();
	require('../src/mainProcess');
	const errors = [];
	win = new BrowserWindow({
		width: 1100, height: 800, frame: false, show: false,
		webPreferences: { ...require('./isolated-renderer.cjs').preferences('index'), offscreen: true, backgroundThrottling: false }
	});
	win.webContents.on('console-message', event => {
		if (event.level === 'error' || event.level === 3) errors.push(event.message);
	});
	await win.loadFile(path.join(__dirname, '../public/index.html'));
	win.show();
	win.focus();
	win.webContents.focus();
	const student = '#participation-student-list .participation-student';
	const scoreVisible = `document.querySelector('${student}')?.innerText.includes('5')`;
	async function checkPoints(expected) {
		await until(`document.querySelector('${student}')?.checkVisibility() && ${scoreVisible} === ${expected.length > 0}`);
		const active = sessions.getActiveSession();
		assert.equal(active.id, id);
		assert.deepEqual(active.participationEntries.map(entry => entry.points), expected);
		assert.deepEqual(fs.readFileSync(file), original, 'Participation must not change the workbook');
		return active;
	}
	await until(`document.querySelector('#class-list button')?.textContent === 'Test' && !document.querySelector('#content').dataset.pageMotion`);
	await checkPoints([]);
	await pause(500);
	await click(student);
	await until(`document.querySelector('#participation-modal.modal-open .participation-score:nth-child(5) strong')?.innerText === '5'`);
	await pause(450);
	await click('#participation-score-list .participation-score:nth-child(5)');
	await until(`!document.querySelector('#participation-modal').checkVisibility()`);
	const saved = await checkPoints([5]);

	await click('#participation-view #participation-undo-btn');
	const undone = await checkPoints([]);
	assert.deepEqual(undone.undoneParticipationEntries, saved.participationEntries);
	await click('#participation-view #participation-redo-btn');
	const restored = await checkPoints([5]);
	assert.deepEqual(restored.participationEntries, saved.participationEntries);
	await pause(350);
	if (process.env.REPETIERER_TEST_SCREENSHOTS) fs.writeFileSync(path.join(profile, 'participation.png'), (await win.webContents.capturePage()).toPNG());

	await click('#drawer-toggle');
	await until(`document.querySelector('#drawer.drawer-open:not([data-motion-state])') !== null`);
	await click('#drawer-protocol-view-btn');
	await until(`!document.querySelector('#drawer-content').dataset.viewMotion && document.querySelector('#backup-btn').checkVisibility()`);
	// Only the native folder picker is replaced. Export the actual CSV and PDF in the fixture.
	dialog.showOpenDialogSync = (_window, options) => {
		assert.equal(options.title, 'Sitzungsprotokoll exportieren');
		return [profile];
	};
	let printSource;
	app.once('browser-window-created', (_event, printWindow) => {
		printWindow.webContents.once('did-finish-load', () => {
			printSource = decodeURIComponent(printWindow.webContents.getURL());
		});
	});
	await click('#export-protocol-btn');
	await until(`window.notify.getActive().some(item => item.title === 'Protokoll exportiert')`);
	const exported = ext => fs.readFileSync(path.join(profile, fs.readdirSync(profile).find(name => name.endsWith(ext))));
	const csv = exported('.csv').toString('utf8').trim().split('\n');
	assert.equal(csv.length, 2);
	assert.match(csv[1], /"Anna";"Mündliche Mitarbeit";"5";"Session gespeichert"/);
	assert.match(printSource, /<td>Mündliche Mitarbeit<\/td><td>5<\/td><td>Session gespeichert<\/td>/);
	assert.equal(exported('.pdf').subarray(0, 5).toString(), '%PDF-');
	await evaluate('window.notify.clear()');
	await click('#backup-btn');
	const item = '#backup-list .backup-item[data-type="participation"]';
	await until(`document.querySelector('${item}')?.checkVisibility()`);
	assert.equal(await evaluate(`document.querySelectorAll('${item}').length`), 1);
	assert.match(await evaluate(`document.querySelector('${item}').innerText`), /Anna/);
	assert.deepEqual(fs.readFileSync(file), original);
	assert.deepEqual(errors, []);
	console.log('PARTICIPATION_HISTORY_UI_PASS', profile);
	win.destroy();
	app.quit();
}).catch(error => {
	console.error(error, profile);
	win?.destroy();
	app.exit(1);
});
