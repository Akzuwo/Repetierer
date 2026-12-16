const {BrowserWindow, app, ipcMain} = require('electron');
const fs = require('fs');
const path = require('path');
if (process.argv.includes('--background-api')) {
  require('./src/localApi/lifecycle').runBackground(app);
  return;
}
if (!app.isPackaged && process.env.REPETIERER_DEV_USER_DATA) {
	const devUserData = path.resolve(process.env.REPETIERER_DEV_USER_DATA);
	fs.mkdirSync(devUserData, { recursive: true });
	app.setPath('userData', devUserData);
}
if (!app.requestSingleInstanceLock()) { app.quit(); return; }
const crashHandler=require('./src/crashHandler').installCrashHandler({app,ipcMain,dialog:require('electron').dialog,crashReporter:require('electron').crashReporter});
require('./src/mainProcess.js');
const closeGuard=require('./src/sessionCloseGuard').createSessionCloseGuard({app,ipcMain,getActiveSession:()=>require('./src/teachingSessions').createTeachingSessionStore(require('./src/storage').getPaths().teachingSessionsPath).getActiveSession(),isSaving:()=>require('./src/mainProcess').getSessionFinishState().saving});

let mainWindow;
let splashWindow;
let autoUpdater;
const isDebugMode = require('./src/debugFlags').isDebugMode(process.argv);
const debugUpdate = require('./src/debugUpdate').createDebugUpdate({
	enabled: isDebugMode,
	version: app.getVersion(),
	send: sendUpdateStatus,
	restart: () => {
		fs.writeFileSync(path.join(app.getPath('userData'), 'debug-update-state.json'), JSON.stringify({previousPid:process.pid}));
        crashHandler.journal.clean();
		app.relaunch();
		app.exit(0);
	}
});
ipcMain.on('debug-update-show', (event, mode) => {
	if (event.sender === mainWindow?.webContents) debugUpdate.show(mode);
});
ipcMain.on('debug-update-cancel', event => {
	if (event.sender === mainWindow?.webContents) debugUpdate.cancel();
});
const mainWindowSize = { width: 1100, height: 800 };
const startupWindowSize = { width: 560, height: 260 };
let updateDownloadApproved = false;
let updateCheckStarted = false;
let updateListenersRegistered = false;
let availableUpdateInfo;
const updateFeed = {
	provider: 'github',
	owner: 'Akzuwo',
	repo: 'Repetierer',
	releaseType: 'release'
};

if (process.platform === 'win32') {
	app.setAppUserModelId('net.srpnt3.repetierer');
}

const preloadDirectory = app.isPackaged ? path.join(__dirname, 'public', 'preloads') : require('./scripts/build-preloads.cjs').build();
function getWindowPreferences(page) {
	return {
		preload: path.join(preloadDirectory, page + '.cjs'),
		nodeIntegration: false,
		contextIsolation: true,
		sandbox: true,
		spellcheck: false,
		devTools: isDebugMode,
		additionalArguments: isDebugMode ? ['--repetierer-debug'] : [],
		offscreen: !app.isPackaged && process.env.REPETIERER_UI_TEST === '1',
		backgroundThrottling: true
	};
}

function restrictNavigation(win) {
	win.webContents.setWindowOpenHandler(() => ({action:'deny'}));
	win.webContents.on('will-navigate', event => event.preventDefault());
	win.webContents.on('will-attach-webview', event => event.preventDefault());
}

function createSplashWindow() {
	splashWindow = new BrowserWindow({
		width: startupWindowSize.width,
		height: startupWindowSize.height,
		resizable: false,
		transparent: true,
		backgroundColor: '#00000000',
		frame: false,
		center: true,
		icon: path.join(__dirname, 'public', 'icons', 'icon.ico'),
		webPreferences: getWindowPreferences('splash'),
	});

	console.log('Splash erstellt');
	restrictNavigation(splashWindow);
	splashWindow.loadFile(path.join(__dirname, 'public', 'splash.html'));
	splashWindow.on('closed', () => {
		splashWindow = null;
	});
}

function createMainWindow() {
	if (mainWindow && !mainWindow.isDestroyed()) return;

	mainWindow = new BrowserWindow({
		width: mainWindowSize.width,
		height: mainWindowSize.height,
		resizable: false,
		transparent: true,
		backgroundColor: '#00000000',
		frame: false,
		center: true,
		show: false,
		icon: path.join(__dirname, 'public', 'icons', 'icon.ico'),
		webPreferences: getWindowPreferences('index'),
	});

	closeGuard.attach(mainWindow);
    crashHandler.attach(mainWindow);
	require('./src/notifications').registerWindow(mainWindow);
	console.log('MainWindow erstellt');
	restrictNavigation(mainWindow);
	mainWindow.loadFile(path.join(__dirname, 'public', 'index.html'));
	mainWindow.once('ready-to-show', () => {
		if (!mainWindow || mainWindow.isDestroyed()) return;
		console.log('MainWindow ready');
		mainWindow.show();
		closeSplashWindow();
	});
	mainWindow.webContents.on('did-finish-load', () => {
		if (isDebugMode) {
			const marker = path.join(app.getPath('userData'), 'debug-update-state.json');
			try {
				if (fs.existsSync(marker)) {
					const state = JSON.parse(fs.readFileSync(marker, 'utf8'));
					fs.unlinkSync(marker);
					fs.writeFileSync(path.join(app.getPath('userData'), 'debug-update-completed.json'), JSON.stringify({...state,pid:process.pid}));
					sendUpdateStatus('installed', {version:app.getVersion(),simulated:true});
				}
			} catch { sendUpdateStatus('error', {message:'Die Update-Simulation konnte nicht abgeschlossen werden.'}); }
		}
		notifyInstalledUpdateIfNeeded();
		checkForUpdatesWithConsent();
	});
	mainWindow.on('restore', () => {
		sendWindowRestored();
	});
	mainWindow.on('closed', () => {
		mainWindow = null;
	});
}

function closeSplashWindow() {
	if (!splashWindow || splashWindow.isDestroyed()) return;
	splashWindow.close();
	console.log('Splash geschlossen');
}

function createApp() {
	createSplashWindow();
}

function sendWindowRestored() {
	if (mainWindow && !mainWindow.isDestroyed() && mainWindow.webContents) {
		mainWindow.webContents.send('window-restored');
	}
}

ipcMain.on('startup-splash-finished', () => {
	createMainWindow();
});

function checkForUpdatesWithConsent() {
	if (updateCheckStarted) return;
	updateCheckStarted = true;

	if (!app.isPackaged || isDebugMode) {
		console.log('Update check skipped in development mode.');
		return;
	}

	autoUpdater = getAutoUpdater();
	autoUpdater.autoDownload = false;
	autoUpdater.autoInstallOnAppQuit = false;
	autoUpdater.setFeedURL(updateFeed);
	registerUpdaterListeners();

	sendUpdateStatus('checking');
	autoUpdater.checkForUpdates().catch(error => {
		console.error('Update check failed:', error);
		sendUpdateStatus('error', {
			message: 'Update-Prüfung fehlgeschlagen.',
			error: getErrorMessage(error)
		});
	});
}

function getAutoUpdater() {
	if (!autoUpdater) {
		autoUpdater = require('electron-updater').autoUpdater;
	}
	return autoUpdater;
}

function registerUpdaterListeners() {
	if (updateListenersRegistered) return;
	updateListenersRegistered = true;

	autoUpdater.on('error', error => {
		console.error('Update error:', error);
		sendUpdateStatus('error', {
			message: 'Beim Update ist ein Fehler aufgetreten.',
			error: getErrorMessage(error)
		});
	});

	autoUpdater.on('update-available', async info => {
		console.log('Update available:', info.version);
		availableUpdateInfo = info;
		sendUpdateStatus('available', {
			version: info.version
		});
	});

	autoUpdater.on('update-not-available', info => {
		console.log('No update available:', info.version);
		sendUpdateStatus('not-available', {
			version: info.version
		});
	});

	autoUpdater.on('download-progress', progress => {
		const percent = Number(progress.percent || 0).toFixed(1);
		console.log(`Update download progress: ${percent}%`);
		sendUpdateStatus('progress', {
			percent: Number(percent)
		});
	});

	autoUpdater.on('update-downloaded', async info => {
		if (!updateDownloadApproved) {
			console.log('Update downloaded event ignored because no user approval was recorded.');
			return;
		}

		console.log('Update downloaded:', info.version);
		sendUpdateStatus('downloaded', {
			version: info.version
		});

		setTimeout(() => installDownloadedUpdate(info), 700);
	});
}

ipcMain.on('update-download-approved', async event => {
	if (event.sender !== mainWindow?.webContents) return;
	try { if (await debugUpdate.approve()) return; }
	catch { sendUpdateStatus('error', {message:'Die Update-Simulation ist fehlgeschlagen.'}); return; }
	if (!app.isPackaged) {
		sendUpdateStatus('error', {
			message: 'Updates sind im Entwicklungsmodus deaktiviert.'
		});
		return;
	}

	if (!availableUpdateInfo) {
		sendUpdateStatus('error', {
			message: 'Es ist kein Update zum Herunterladen verfügbar.'
		});
		return;
	}

	updateDownloadApproved = true;
	sendUpdateStatus('downloading', {
		version: availableUpdateInfo.version,
		percent: 0
	});

	try {
		await autoUpdater.downloadUpdate();
	} catch (error) {
		console.error('Update download failed:', error);
		sendUpdateStatus('error', {
			message: 'Update-Download fehlgeschlagen.',
			error: getErrorMessage(error)
		});
	}
});

function installDownloadedUpdate(info) {
	sendUpdateStatus('installing', {
		version: info.version
	});

	try {
		writeUpdateState({
			pendingInstalledVersion: info.version
		});
		autoUpdater.quitAndInstall(true, true);
	} catch (error) {
		console.error('Silent update install failed:', error);
		writeUpdateState({});
		sendUpdateStatus('error', {
			message: 'Das Update konnte nicht automatisch installiert werden. Bitte installiere es über den heruntergeladenen Installer.',
			error: getErrorMessage(error)
		});
	}
}

function notifyInstalledUpdateIfNeeded() {
	const updateState = readUpdateState();
	if (updateState.pendingInstalledVersion && updateState.pendingInstalledVersion === app.getVersion()) {
		sendUpdateStatus('installed', {
			version: app.getVersion(),
			message: 'Update erfolgreich installiert'
		});
		writeUpdateState({});
	}
}

function sendUpdateStatus(status, data) {
	const payload = Object.assign({ status: status }, data || {});
	if (mainWindow && !mainWindow.isDestroyed() && mainWindow.webContents) {
		mainWindow.webContents.send('update-status', payload);
	}
}

function getUpdateStatePath() {
	return path.join(app.getPath('userData'), 'update-state.json');
}

function readUpdateState() {
	try {
		const updateStatePath = getUpdateStatePath();
		if (!fs.existsSync(updateStatePath)) return {};
		return JSON.parse(fs.readFileSync(updateStatePath, 'utf8'));
	} catch (error) {
		console.error('Could not read update state:', error);
		return {};
	}
}

function writeUpdateState(updateState) {
	try {
		const updateStatePath = getUpdateStatePath();
		fs.mkdirSync(path.dirname(updateStatePath), { recursive: true });
		fs.writeFileSync(updateStatePath, JSON.stringify(updateState || {}, null, 2), 'utf8');
	} catch (error) {
		console.error('Could not write update state:', error);
	}
}

function getErrorMessage(error) {
	if (!error) return '';
	return error.message || String(error);
}

// main method
app.whenReady().then(() => {
  if (app.isPackaged) {
    try { require('./src/localApi/lifecycle').reconcile({app,profile:app.getPath('userData'),enabled:require('./src/storage').getAppSettings().localApiEnabled}); }
    catch { require('./src/notifications').error('Der lokale API-Dienst konnte nicht gestartet werden.'); }
  }
  createApp();
});

app.on('window-all-closed', () => {
	if (process.platform !== 'darwin') app.quit();
});

app.on('activate', () => {
	if (BrowserWindow.getAllWindows().length === 0) createApp();
});
