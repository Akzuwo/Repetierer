// Test-only access to modules used by the desktop UI fixtures. This bundle
// lives in a temporary directory and never ships or runs in the page world.
const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const builder = require('./build-preloads.cjs');
const directory = fs.mkdtempSync(path.join(os.tmpdir(),'repetierer-ui-preloads-'));
builder.build(directory, name => ({stdin:{
	resolveDir:path.resolve(__dirname,'../public'),
	contents:`require('./${name}-preload.js');
		window.addEventListener('DOMContentLoaded', () => {
		const modules = {electron:require('electron'), './uiMotion':require('./uiMotion'), './vendor/ui-motion':require('./vendor/ui-motion')};
		window.testHasDebugFlag = process.argv.includes('--repetierer-debug');
		window.require = name => modules[name.replace(/\\.js$/, '')];
		}, {once:true});`
}}));
exports.preferences = name => ({
	nodeIntegration:false, contextIsolation:true, sandbox:true, preload:path.join(directory,name+'.cjs')
});
exports.useForApp = () => { builder.build = () => directory; };
exports.evaluate = (win, code, userGesture = false) => win.webContents.executeJavaScriptInIsolatedWorld(999, [{code}], userGesture);
