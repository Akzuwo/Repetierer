const {app} = require('electron');
if (!app) {
	const env={...process.env};
	delete env.ELECTRON_RUN_AS_NODE;
	const run=require('node:child_process').spawnSync(require('electron'), [__filename], {env,stdio:'inherit',windowsHide:true,timeout:60000});
	process.exit(run.status ?? 1);
}
const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const assert = require('node:assert/strict');
const profile = fs.mkdtempSync(path.join(os.tmpdir(),'repetierer-preload-'));
app.setPath('userData',profile);
process.env.REPETIERER_DEV_USER_DATA = profile;
process.env.REPETIERER_UI_TEST = '1';
const checked = [];
const fail = error => { console.error(error); app.exit(1); };
setTimeout(()=>fail(new Error('Startup timed out')),40000);
app.on('browser-window-created', (_event,win) => {
	const contents = win.webContents;
	contents.on('preload-error', (_event,_preload,error) => fail(error));
	contents.once('did-finish-load', () => check(contents).catch(fail));
});
async function check(contents) {
	const name = path.basename(new URL(contents.getURL()).pathname,'.html');
	if (!['index','splash'].includes(name)) return;
	const prefs = contents.getLastWebPreferences();
	assert.equal(prefs.nodeIntegration,false);
	assert.equal(prefs.contextIsolation,true);
	assert.equal(prefs.sandbox,true);
	assert.equal(prefs.webSecurity,true);
	assert.equal(prefs.nodeIntegrationInSubFrames,false);
	const page = await contents.executeJavaScript(`[
		typeof window.require,typeof window.process,typeof window.ipcRenderer,
		typeof window.notify,typeof window.Buffer,document.scripts.length
	]`);
	assert.deepEqual(page,['undefined','undefined','undefined','undefined','undefined',0]);
	if (name === 'index') {
		const ready = await contents.executeJavaScriptInIsolatedWorld(999,[{code:
			"typeof window.notify?.success==='function' && typeof window.require==='undefined' && !!document.getElementById('assessment-view')"}]);
		assert.ok(ready);
		assert.equal(await contents.executeJavaScript("window.open('about:blank') === null"), true);
	}
	checked.push(name);
	if (checked.length===2) {
		assert.deepEqual(checked.sort(),['index','splash']);
		console.log('ISOLATED_PRELOAD_PASS main and splash, page has no Node or IPC, popups blocked');
		app.exit(0);
	}
}
require('../app.js');
