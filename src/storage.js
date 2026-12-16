const {normalizeDuration: normalizeNotificationDuration} = require('./notificationPolicy');
const { app } = require('electron');
const fs = require('fs');
const path = require('path');
const { writeFile, writeJson } = require('./atomicFile');

const defaultAppSettings = {
	theme: 'midnight',
	homeworkEnabled:true,
	homeworkJokerThreshold:2,
	homeworkWeight:1.2,
	extraJokerAfterThreeGrades: false,
	probabilityDecreaseFactor: 3,
	boostNeverSelected: false,
	neverSelectedBoostFactor: 3,
	visualEffectsEnabled: false,
	wiggersRuleEnabled: true,
	notificationDurationSeconds: 6,
	wiggersRuleDurationMinutes: 120
};
const MAX_BACKUP_PREVIEW_ENTRIES = 100;
const MAX_LOG_READ_BYTES = 200 * 1024;

function getPaths() {
	const storageDir = app.getPath('userData');
	return {
		storageDir: storageDir,
		settingsPath: path.join(storageDir, 'settings.json'),
		backupPath: path.join(storageDir, 'backup.json'),
		migrationsPath: path.join(storageDir, 'migrations.json'),
		logPath: path.join(storageDir, 'repetierer.log'),
		assessmentPath: path.join(storageDir, 'mitmachnoten.json'),
		teachingSessionsPath: path.join(storageDir, 'unterrichtssessions.json'),
		integrationEnvPath: path.join(storageDir, 'repetierer.env'),
		brevoEnvPath: path.join(storageDir, 'brevo-smtp.env')
	};
}

function ensureStorageDir() {
	const storageDir = getPaths().storageDir;
	if (!fs.existsSync(storageDir)) {
		fs.mkdirSync(storageDir, { recursive: true });
	}
}

function readJson(filePath, fallback) {
	try {
		ensureStorageDir();
		if (!fs.existsSync(filePath)) return fallback;
		return JSON.parse(fs.readFileSync(filePath, 'utf8'));
	} catch (error) {
		return fallback;
	}
}

function getSettings() {
	return readJson(getPaths().settingsPath, {});
}

function saveSettings(settings) {
	writeJson(getPaths().settingsPath, Object.assign({}, getSettings(), settings));
}

function getLastShownUpdateVersion() {
	return getSettings().lastShownUpdateVersion || '';
}

function saveLastShownUpdateVersion(version) {
	saveSettings({ lastShownUpdateVersion: version || '' });
}

function getWiggersRulePenalties() {
	return getSettings().wiggersRulePenalties || {};
}

function saveWiggersRulePenalty(key, expiresAt) {
	const penalties = getWiggersRulePenalties();
	penalties[key] = expiresAt;
	saveSettings({ wiggersRulePenalties: penalties });
}

function removeWiggersRulePenalty(key) {
	const penalties = getWiggersRulePenalties();
	delete penalties[key];
	saveSettings({ wiggersRulePenalties: penalties });
}

function clearWiggersRulePenalties() {
	saveSettings({ wiggersRulePenalties: {} });
}

function getMigrations() {
	const migrations = readJson(getPaths().migrationsPath, { files: {} });
	if (!migrations.files) migrations.files = {};
	return migrations;
}

function getFileMigrationStatus(filePath, migrationId) {
	const fileId = getFileIdentifier(filePath);
	if (!fileId || !migrationId) {
		return {
			hasFile: false,
			fileId: '',
			completed: false
		};
	}

	const migrations = getMigrations();
	const fileMigrations = migrations.files[fileId] || {};
	return {
		hasFile: true,
		fileId: fileId,
		completed: !!fileMigrations[migrationId],
		completedAt: fileMigrations[migrationId] && fileMigrations[migrationId].completedAt
	};
}

function markFileMigrationCompleted(filePath, migrationId, details) {
	const fileId = getFileIdentifier(filePath);
	if (!fileId || !migrationId) return false;

	const migrations = getMigrations();
	if (!migrations.files[fileId]) migrations.files[fileId] = {};
	migrations.files[fileId][migrationId] = Object.assign({}, details || {}, {
		filePath: path.resolve(filePath),
		completedAt: new Date().toISOString()
	});
	writeJson(getPaths().migrationsPath, migrations);
	return true;
}

function getFileIdentifier(filePath) {
	if (!filePath) return '';
	let resolvedPath;
	try {
		resolvedPath = fs.realpathSync.native ? fs.realpathSync.native(filePath) : fs.realpathSync(filePath);
	} catch (error) {
		resolvedPath = path.resolve(filePath);
	}
	return process.platform === 'win32' ? resolvedPath.toLowerCase() : resolvedPath;
}

function getAppSettings(settings = getSettings()) {
	return Object.assign({}, defaultAppSettings, {
		homeworkEnabled:settings.homeworkEnabled !== false,
		homeworkJokerThreshold:Number.isInteger(Number(settings.homeworkJokerThreshold)) && Number(settings.homeworkJokerThreshold)>=1 && Number(settings.homeworkJokerThreshold)<=20 ? Number(settings.homeworkJokerThreshold) : 2,
		homeworkWeight:Number.isFinite(Number(settings.homeworkWeight)) && Number(settings.homeworkWeight)>=.1 && Number(settings.homeworkWeight)<=5 ? Math.round(Number(settings.homeworkWeight)*10)/10 : 1.2,
		theme: normalizeTheme(settings.theme),
		aiIntegrationEnabled: settings.aiIntegrationEnabled !== false,
		localApiEnabled: settings.localApiEnabled !== false,
		localMailDailyLimit: Number.isInteger(Number(settings.localMailDailyLimit)) && Number(settings.localMailDailyLimit)>=1 && Number(settings.localMailDailyLimit)<=1000 ? Number(settings.localMailDailyLimit) : 200,
		notificationDurationSeconds: normalizeNotificationDuration(settings.notificationDurationSeconds),
		extraJokerAfterThreeGrades: !!settings.extraJokerAfterThreeGrades,
		probabilityDecreaseFactor: normalizeFactor(settings.probabilityDecreaseFactor, defaultAppSettings.probabilityDecreaseFactor),
		boostNeverSelected: !!settings.boostNeverSelected,
		neverSelectedBoostFactor: normalizeFactor(settings.neverSelectedBoostFactor, defaultAppSettings.neverSelectedBoostFactor),
		visualEffectsEnabled: !!settings.visualEffectsEnabled,
		wiggersRuleEnabled: settings.wiggersRuleEnabled !== false,
		wiggersRuleDurationMinutes: normalizeDuration(settings.wiggersRuleDurationMinutes, defaultAppSettings.wiggersRuleDurationMinutes)
	});
}

const CLASS_SETTING_KEYS=['extraJokerAfterThreeGrades','probabilityDecreaseFactor','boostNeverSelected','neverSelectedBoostFactor','wiggersRuleEnabled','wiggersRuleDurationMinutes','homeworkEnabled','homeworkJokerThreshold','homeworkWeight'];
const GLOBAL_SETTING_KEYS=['theme','visualEffectsEnabled','notificationDurationSeconds','localApiEnabled','localMailDailyLimit'];
function classSettingsKey(filePath,className) {return JSON.stringify([getFileIdentifier(filePath),className]);}
function getClassSettings(filePath,className) {
 const settings=getSettings(),key=classSettingsKey(filePath,className);
 const rules=filePath&&className&&Object.hasOwn(settings.classSettings||{},key)?settings.classSettings[key]:{};
 return getAppSettings({...settings,...rules});
}
function saveScopedSettings(settings,filePath,className) {
 const persisted=getSettings(), normalized=getAppSettings({...persisted,...settings});
 const changes=Object.fromEntries(GLOBAL_SETTING_KEYS.filter(key=>Object.hasOwn(settings,key)).map(key=>[key,normalized[key]]));
 if(filePath && className && CLASS_SETTING_KEYS.some(key=>Object.hasOwn(settings,key))) {
  const rules=getAppSettings({...getClassSettings(filePath,className),...settings});
  changes.classSettings={...persisted.classSettings,[classSettingsKey(filePath,className)]:Object.fromEntries(CLASS_SETTING_KEYS.map(key=>[key,rules[key]]))};
  if(settings.wiggersRuleEnabled===false)changes.wiggersRulePenalties=Object.fromEntries(Object.entries(persisted.wiggersRulePenalties||{}).filter(([key])=>!key.startsWith(`${filePath}::${className}::`)));
 }
 saveSettings(changes);
}

function saveAppSettings(settings) {
	const wiggersRuleEnabled = settings.wiggersRuleEnabled !== false;
	saveSettings({
		localApiEnabled: settings.localApiEnabled ?? getAppSettings().localApiEnabled,
		localMailDailyLimit: getAppSettings({...getSettings(),...settings}).localMailDailyLimit,
		homeworkEnabled:settings.homeworkEnabled !== false,
		homeworkJokerThreshold:Number.isInteger(Number(settings.homeworkJokerThreshold)) && Number(settings.homeworkJokerThreshold)>=1 && Number(settings.homeworkJokerThreshold)<=20 ? Number(settings.homeworkJokerThreshold) : 2,
		homeworkWeight:Number.isFinite(Number(settings.homeworkWeight)) && Number(settings.homeworkWeight)>=.1 && Number(settings.homeworkWeight)<=5 ? Math.round(Number(settings.homeworkWeight)*10)/10 : 1.2,
		theme: normalizeTheme(settings.theme),
		notificationDurationSeconds: normalizeNotificationDuration(settings.notificationDurationSeconds),
		extraJokerAfterThreeGrades: !!settings.extraJokerAfterThreeGrades,
		probabilityDecreaseFactor: normalizeFactor(settings.probabilityDecreaseFactor, defaultAppSettings.probabilityDecreaseFactor),
		boostNeverSelected: !!settings.boostNeverSelected,
		neverSelectedBoostFactor: normalizeFactor(settings.neverSelectedBoostFactor, defaultAppSettings.neverSelectedBoostFactor),
		visualEffectsEnabled: !!settings.visualEffectsEnabled,
		wiggersRuleEnabled: wiggersRuleEnabled,
		wiggersRuleDurationMinutes: normalizeDuration(settings.wiggersRuleDurationMinutes, defaultAppSettings.wiggersRuleDurationMinutes),
		...(wiggersRuleEnabled ? {} : { wiggersRulePenalties: {} })
	});
}

function setAiIntegrationEnabled(enabled) {saveSettings({aiIntegrationEnabled:enabled === true});}

function normalizeTheme(value) {
	return value === 'classic' ? 'classic' : defaultAppSettings.theme;
}

function normalizeFactor(value, fallback) {
	const factor = Number(value);
	if (!Number.isFinite(factor)) return fallback;
	return Math.max(1.1, Math.min(10, factor));
}

function normalizeDuration(value, fallback) {
	const duration = Number(value);
	if (!Number.isFinite(duration)) return fallback;
	return Math.max(1, Math.min(480, Math.round(duration)));
}

function getExcelFilePath() {
	return getSettings().excelFilePath;
}

function saveExcelFilePath(filePath) {
	saveSettings({ excelFilePath: filePath });
}

function getBackup() {
	const backup = readJson(getPaths().backupPath, { entries: [] });
	if (!backup.entries) backup.entries = [];
	if (!backup.pendingExcelEntries) backup.pendingExcelEntries = [];
	return backup;
}

function getBackupPreview(limit, sessions = []) {
	const backup = getBackup();
	const entries = require('./participationHistory').mergeHistory(backup.entries, sessions);
	const entryLimit = Number.isInteger(limit) && limit > 0 ? limit : MAX_BACKUP_PREVIEW_ENTRIES;
	return {
		entries: entries.slice(-entryLimit),
		pendingExcelEntries: backup.pendingExcelEntries,
		totalEntries: entries.length
	};
}

// Keep the last 100 versions in the profile, outside the JSON sent to the renderer.
// An extra slot lets us commit the new version before reusing an older one.
function versionPath(slot) {
	if (!Number.isInteger(slot) || slot < 0 || slot > MAX_BACKUP_PREVIEW_ENTRIES) throw new Error('Ungültige Backup-Version.');
	return path.join(getPaths().storageDir, 'backup-versions', `stand-${slot}.xlsx`);
}

function captureWorkbook(backup, entry) {
	delete entry.snapshot; // Redo must never reuse the previous version.
	if (!entry.excelWriteSucceeded || !entry.filePath) return;
	const file = getFileIdentifier(entry.filePath);
	if (backup.pendingExcelEntries.some(item => !item.filePath || getFileIdentifier(item.filePath) === file)) return;
	const versions = backup.entries.filter(item => item.snapshot);
	const used = new Set(versions.map(item => item.snapshot.slot));
	let slot = 0;
	while (used.has(slot)) slot++;
	try {
		const bytes = fs.readFileSync(entry.filePath);
		writeFile(versionPath(slot), bytes);
		entry.snapshot = { slot, sha256: require('node:crypto').createHash('sha256').update(bytes).digest('hex') };
		if (versions.length >= MAX_BACKUP_PREVIEW_ENTRIES) delete versions[0].snapshot;
	} catch (error) {
		// Keep the confirmed journal entry even if the profile cannot hold another XLSX.
		logEvent('Dateistand konnte nicht gesichert werden', { code: error.code });
	}
}

function addBackupEntry(entry) {
	const backup = getBackup();
	const backupEntry = Object.assign({}, entry, {
		id: `${Date.now()}-${Math.random().toString(16).slice(2)}`,
		createdAt: new Date().toISOString()
	});
	backup.entries.push(backupEntry);
	captureWorkbook(backup, backupEntry);
	writeJson(getPaths().backupPath, backup);
	return backupEntry;
}

function addPendingExcelEntry(entry) {
	const backup = getBackup();
	const pendingEntry = Object.assign({}, entry, {
		id: `${Date.now()}-${Math.random().toString(16).slice(2)}`,
		backupEntryId: entry && entry.id,
		createdAt: new Date().toISOString()
	});
	backup.pendingExcelEntries.push(pendingEntry);
	writeJson(getPaths().backupPath, backup);
	return pendingEntry;
}

function getPendingExcelEntries() {
	return getBackup().pendingExcelEntries;
}

function removePendingExcelEntries(ids) {
	const idSet = new Set(ids || []);
	const backup = getBackup();
	backup.pendingExcelEntries = backup.pendingExcelEntries.filter(entry => !idSet.has(entry.id));
	writeJson(getPaths().backupPath, backup);
}

function markPendingExcelApplied(ids) {
	const backup = getBackup(), applied = new Set(ids);
	const entries = backup.pendingExcelEntries.filter(entry => applied.has(entry.id));
	const backupIds = new Set(entries.map(entry => entry.backupEntryId));
	backup.pendingExcelEntries = backup.pendingExcelEntries.filter(entry => !applied.has(entry.id));
	for (const entry of backup.entries) {
		if (!backupIds.has(entry.id)) continue;
		entry.excelWriteSucceeded = true;
		delete entry.excelWriteReason;
		delete entry.excelWriteError;
	}
	// A batch produces one file. Only the last confirmed change can own that version.
	const file = getFileIdentifier(entries.at(-1)?.filePath);
	if (file) {
		const last = backup.entries.findLast(entry => entry.excelWriteSucceeded && getFileIdentifier(entry.filePath) === file);
		if (last && backupIds.has(last.id)) captureWorkbook(backup, last);
	}
	writeJson(getPaths().backupPath, backup);
	return backupIds;
}

function removeBackupEntries(ids) {
	const idSet = new Set(ids || []);
	const backup = getBackup();
	backup.entries = backup.entries.filter(entry => !idSet.has(entry.id));
	writeJson(getPaths().backupPath, backup);
}

function logEvent(message, details) {
	try {
		ensureStorageDir();
		const payload = details ? ` ${JSON.stringify(details)}` : '';
		const line = `[${new Date().toISOString()}] ${message}${payload}\n`;
		fs.appendFileSync(getPaths().logPath, line, 'utf8');
	} catch (error) {
		console.error('Logging fehlgeschlagen:', error);
	}
}

function getLogs() {
	try {
		ensureStorageDir();
		const logPath = getPaths().logPath;
		if (!fs.existsSync(logPath)) return '';
		const stats = fs.statSync(logPath);
		if (stats.size <= MAX_LOG_READ_BYTES) return fs.readFileSync(logPath, 'utf8');

		const fd = fs.openSync(logPath, 'r');
		try {
			const buffer = Buffer.alloc(MAX_LOG_READ_BYTES);
			fs.readSync(fd, buffer, 0, MAX_LOG_READ_BYTES, stats.size - MAX_LOG_READ_BYTES);
			const text = buffer.toString('utf8');
			const firstNewline = text.indexOf('\n');
			const trimmedText = firstNewline >= 0 ? text.slice(firstNewline + 1) : text;
			return `[Log gekuerzt: zeige die letzten ${Math.round(MAX_LOG_READ_BYTES / 1024)} KB]\n${trimmedText}`;
		} finally {
			fs.closeSync(fd);
		}
	} catch (error) {
		return `Logs konnten nicht gelesen werden: ${error && error.message ? error.message : String(error)}`;
	}
}

module.exports = {
	versionPath,
 getFileIdentifier,
 markPendingExcelApplied,
 getClassSettings,saveScopedSettings,CLASS_SETTING_KEYS,GLOBAL_SETTING_KEYS,
	setAiIntegrationEnabled,
	getBackup,
	getBackupPreview,
	getAppSettings,
	getFileMigrationStatus,
	getWiggersRulePenalties,
	getPendingExcelEntries,
	getExcelFilePath,
	saveExcelFilePath,
	saveAppSettings,
	markFileMigrationCompleted,
	saveWiggersRulePenalty,
	removeWiggersRulePenalty,
	clearWiggersRulePenalties,
	addBackupEntry,
	addPendingExcelEntry,
	removePendingExcelEntries,
	removeBackupEntries,
	logEvent,
	getLogs,
	getPaths,
	getLastShownUpdateVersion,
	saveLastShownUpdateVersion
};
