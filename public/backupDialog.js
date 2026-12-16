const { ipcRenderer } = require('electron');
const motion = require('./uiMotion');
const notify = require('./notifications');
const { askQuestion } = require('./questions');

function label(entry) {
	if (entry.type === 'participation') return `Mündliche Mitarbeit · ${entry.points} ${entry.points === 1 ? 'Punkt' : 'Punkte'}`;
	if (entry.type === 'joker') return 'Joker';
	return entry.type === 'homework' ? `Hausaufgaben · Note ${entry.grade}` : `Note ${entry.grade}`;
}

const date = entry => entry.createdAt ? new Date(entry.createdAt).toLocaleString('de-CH') : 'Unbekanntes Datum';

function describeRestore(plan) {
	const points = plan.points === 1 ? 'Ein späterer Mitarbeitseintrag entfällt.' : `${plan.points} spätere Mitarbeitseinträge entfallen.`;
	if (!plan.excel) return points + ' Die Excel-Datei bleibt unverändert.';
	const action = plan.full
		? `Die gesamte Datei «${plan.fileName}» wird durch die gesicherte Version ersetzt.`
		: plan.count === 1
			? `Eine spätere protokollierte Änderung in «${plan.fileName}» wird rückgängig gemacht.`
			: `${plan.count} spätere protokollierte Änderungen in «${plan.fileName}» werden rückgängig gemacht.`;
	return action + (plan.points ? ' ' + points : '') + '\n\nDie aktuelle Datei wird vorher im selben Ordner gesichert.';
}

function initBackupDialog({ hasDraft, onRestored }) {
	const open = document.getElementById('backup-btn');
	const modal = document.getElementById('backup-modal');
	const list = document.getElementById('backup-list');
	const close = document.getElementById('close-backup-modal');
	const menu = document.getElementById('backup-restore-menu');
	const restore = document.getElementById('backup-restore-btn');
	const undo = document.getElementById('backup-undo-points-btn');
	let selected, busy = false;

	function dismissMenu() {
		if (menu.matches(':popover-open')) menu.hidePopover();
	}
	function dismiss() {
		if (busy) return;
		dismissMenu();
		motion.closeDialog(modal, () => open.focus({ preventScroll: true }));
	}
	open.addEventListener('click', () => ipcRenderer.send('get-backup'));
	close.addEventListener('click', dismiss);
	motion.bindDialogControls(modal, dismiss, () => busy);
	list.addEventListener('scroll', dismissMenu, { passive: true });
	restore.disabled = undo.disabled = true;
	menu.addEventListener('beforetoggle', event => {
		if (event.newState === 'closed') {
			restore.disabled = undo.disabled = true;
			selected?.item.setAttribute('aria-expanded', 'false');
		}
	});
	menu.addEventListener('keydown', event => {
		if (['Escape', 'Tab'].includes(event.key)) {
			event.preventDefault();
			event.stopPropagation();
			dismissMenu();
			selected.item.focus({ preventScroll: true });
		} else if (['ArrowUp', 'ArrowDown', 'Home', 'End'].includes(event.key)) {
			event.preventDefault();
			const first = event.key === 'Home' || (event.key !== 'End' && event.target === undo);
			(first || undo.hidden ? restore : undo).focus();
		}
	});

	function showMenu(event, item, entry) {
		event.preventDefault();
		if (busy) return;
		dismissMenu();
		selected = { item, entry };
		item.focus({ preventScroll: true });
		item.setAttribute('aria-expanded', 'true');
		undo.hidden = undo.disabled = entry.type !== 'participation';
		restore.disabled = false;
		menu.showPopover();
		const rect = item.getBoundingClientRect();
		const mouse = event.type === 'contextmenu' && event.button === 2;
		const x = mouse ? event.clientX : rect.left + 18;
		const y = mouse ? event.clientY : rect.top + rect.height / 2;
		menu.style.left = Math.max(12, Math.min(x, innerWidth - menu.offsetWidth - 12)) + 'px';
		menu.style.top = Math.max(12, Math.min(y, innerHeight - menu.offsetHeight - 12)) + 'px';
		restore.focus({ preventScroll: true });
	}

	async function act(individual) {
		if (busy || !selected) return;
		const { item, entry } = selected;
		dismissMenu();
		item.focus({ preventScroll: true });
		busy = true;
		try {
			const plan = individual ? null : await ipcRenderer.invoke('backup:preview', entry.id);
			if (plan && !plan.success) return notify.warning(plan.error, { title: 'Zurückspringen nicht möglich' });
			if (plan?.unchanged) return notify.info('Es gibt keine späteren Änderungen für diese Datei.');
			if (plan?.excel && hasDraft()) return notify.warning('Schliesse zuerst deine offenen Eingaben ab.');
			const action = individual ? 'Rückgängig' : 'Zurückspringen';
			const summary = individual ? 'Nur diese Bewertung wird zurückgenommen. Alle anderen Einträge bleiben erhalten.' : describeRestore(plan);
			const answer = await askQuestion({
				title: individual ? 'Punkte zurücknehmen?' : 'Zu diesem Stand zurückspringen?',
				content: `${date(entry)} · ${entry.className}\n${entry.personName} · ${label(entry)}\n\n${summary}`,
				buttons: ['Abbrechen', action], focus: 1, highlight: 2, destructive: 2
			});
			if (answer.action !== 'button2') return;
			modal.setAttribute('aria-busy', 'true');
			close.disabled = true;
			close.textContent = 'Wird gespeichert …';
			const result = individual ? await ipcRenderer.invoke('backup:undo-participation', entry)
				: await ipcRenderer.invoke('backup:restore', { id: entry.id, version: plan.version });
			if (!result.success) return notify.error(result.error, { title: 'Änderung nicht möglich' });
			if (individual) {
				ipcRenderer.send('get-backup');
				notify.success(`${entry.personName} · ${entry.points} von 6 Punkten`, { title: 'Mitarbeit rückgängig gemacht' });
			} else {
				motion.closeDialog(modal, () => open.focus({ preventScroll: true }));
				if (result.safetyCopy) onRestored();
				notify.success(result.safetyCopy ? `Sicherung im selben Ordner unter «${result.safetyCopy}».` : 'Die späteren Mitarbeitseinträge wurden zurückgenommen.', { title: 'Stand wiederhergestellt' });
			}
		} catch {
			notify.error('Öffne das Backup erneut und prüfe den aktuellen Stand.', { title: 'Backup konnte nicht verarbeitet werden' });
		} finally {
			busy = close.disabled = false;
			close.textContent = 'Schliessen';
			modal.removeAttribute('aria-busy');
		}
	}
	restore.addEventListener('click', () => act(false));
	undo.addEventListener('click', () => act(true));

	ipcRenderer.on('backup-data', (_event, backup, paths) => {
		dismissMenu();
		const entries = (backup?.entries || []).slice().reverse();
		const updating = modal.classList.contains('modal-open');
		const index = updating ? [...list.children].indexOf(selected?.item) : 0;
		const scrollTop = updating ? list.scrollTop : 0;
		selected = null;
		list.replaceChildren();
		const location = document.getElementById('backup-location');
		location.textContent = backup?.currentFile ? `Geöffnete Datei · ${backup.currentFile}` : 'Keine Excel-Datei geöffnet';
		location.title = paths?.backupPath || '';
		document.getElementById('backup-hint').hidden = !entries.length;
		if (!entries.length || backup.totalEntries > entries.length) {
			const info = document.createElement('p');
			info.className = 'backup-empty';
			info.textContent = entries.length ? `Die letzten ${entries.length} von ${backup.totalEntries} Einträgen` : 'Noch keine Backup-Einträge vorhanden.';
			list.append(info);
		}
		for (const entry of entries) {
			const item = document.createElement('button');
			item.type = 'button';
			item.className = 'backup-item';
			item.dataset.type = entry.type;
			item.setAttribute('aria-haspopup', 'menu');
			item.setAttribute('aria-expanded', 'false');
			item.setAttribute('aria-controls', menu.id);
			const title = document.createElement('strong');
			title.textContent = label(entry);
			const details = document.createElement('span');
			const status = entry.type === 'participation' ? 'Session gespeichert' : entry.excelWriteSucceeded ? 'Excel gespeichert' : 'Excel nicht bestätigt';
			details.textContent = `${date(entry)} · ${entry.className || 'Keine Klasse'} · ${entry.personName || 'Unbekannt'} · ${status}`;
			const file = document.createElement('small');
			file.textContent = entry.filePath || 'Keine Datei zugeordnet';
			item.append(title, details, file);
			for (const type of ['contextmenu', 'click']) item.addEventListener(type, event => showMenu(event, item, entry));
			item.addEventListener('keydown', event => {
				if (event.key === 'ContextMenu' || (event.shiftKey && event.key === 'F10')) showMenu(event, item, entry);
			});
			list.append(item);
		}
		if (!updating) motion.openDialog(modal);
		list.scrollTop = scrollTop;
		(list.children[index]?.closest('button') || list.querySelector('button') || close).focus({ preventScroll: true });
	});
}

module.exports = { initBackupDialog };
