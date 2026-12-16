const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { createTeachingSessionStore } = require('../src/teachingSessions');
const { participationEntry, mergeHistory, setParticipationUndone } = require('../src/participationHistory');

const time = minute => new Date(Date.UTC(2026, 11, 16, 10, minute)).toISOString();
function session(id = 's', minutes = [2, 4, 6]) {
	return {
		id, className: 'L23a', filePath: 'Klassen.xlsx',
		participationEntries: minutes.map(minute => ({
			sessionId: id, id: 'p' + minute, timestamp: time(minute),
			studentId: 0, studentName: 'Ada', points: 5, extra: { source: 'fixture' }
		}))
	};
}

test('merges historical, active and Excel entries chronologically without mutating either source', () => {
	const old = session('old', [0]);
	delete old.filePath;
	const sessions = [session(), old, { id: 'empty' }];
	const excel = [1, 3, 4, 5].map(n => ({ id: 'e' + n, createdAt: time(n), type: 'grade' }));
	const before = structuredClone({ excel, sessions });
	const history = mergeHistory(excel, sessions);
	assert.deepEqual(history.map(item => item.participationId || item.id), ['p0', 'e1', 'p2', 'e3', 'e4', 'p4', 'e5', 'p6']);
	assert.equal(history[0].filePath, undefined);
	assert.deepEqual(history[2], {
		type: 'participation', id: 'participation:s:p2', sessionId: 's', participationId: 'p2',
		createdAt: time(2), filePath: 'Klassen.xlsx', className: 'L23a',
		personId: 0, personName: 'Ada', points: 5
	});
	assert.deepEqual({ excel, sessions }, before);
	const reversed = [...excel].reverse();
	assert.deepEqual(mergeHistory(reversed, sessions).filter(item => item.type === 'grade'), reversed);
	assert.notEqual(participationEntry({ id: 'a:b' }, { id: 'c' }).id, participationEntry({ id: 'a' }, { id: 'b:c' }).id);
});

test('undo and redo retain the exact points and keep both lists in time order across repeated moves', () => {
	const sessions = [session(), session('other')];
	const original = structuredClone(sessions);
	const [a, b, c] = sessions[0].participationEntries.map(entry => participationEntry(sessions[0], entry));
	for (const item of [c, a, b]) assert.equal(setParticipationUndone(sessions, item, true), sessions[0]);
	assert.deepEqual(sessions[0].undoneParticipationEntries, original[0].participationEntries);
	assert.deepEqual(mergeHistory([], sessions), mergeHistory([], [original[1]]));
	assert.throws(() => setParticipationUndone(sessions, b, true), /Mitarbeitseintrag/);
	for (const item of [b, c, a]) setParticipationUndone(sessions, item, false);
	assert.throws(() => setParticipationUndone(sessions, b, false), /Mitarbeitseintrag/);
	assert.deepEqual(sessions[0].participationEntries, original[0].participationEntries);
	assert.deepEqual(sessions[0].undoneParticipationEntries, []);
	assert.deepEqual(sessions[1], original[1]);
});

test('undo changes participation summaries in a temporary store and redo restores them', t => {
	const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'repetierer-participation-'));
	t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
	const file = path.join(dir, 'sessions.json');
	const store = createTeachingSessionStore(file);
	const roster = [{ id: 0, name: 'Ada' }];
	const first = store.startSession('L23a', roster, [], 'Klassen.xlsx').session;
	store.addParticipation(first.id, 0, 6);
	store.addRepetition(first.id, { personId: 0, personName: 'Ada', grade: 5 });
	store.endSession(first.id);
	const active = store.startSession('L23a', roster, [], 'Klassen.xlsx').session;
	store.addParticipation(active.id, 0, 1);
	store.addParticipation(active.id, 0, 2);
	const original = store.readData();
	const summary = store.getParticipationSummary('L23a');
	assert.equal(summary[0].dataSufficient, true);
	const item = mergeHistory([], original.sessions).find(entry => entry.sessionId === first.id);
	function move(undone) {
		const data = store.readData();
		setParticipationUndone(data.sessions, item, undone);
		fs.writeFileSync(file, JSON.stringify(data));
	}
	move(true);
	const [row] = store.getParticipationSummary('L23a');
	assert.equal(row.visitedSessions, 2);
	assert.equal(row.participationRate, 0.5);
	assert.equal(row.ratingCount, 2);
	assert.equal(row.averagePoints, 1.5);
	assert.equal(row.dataSufficient, false);
	assert.deepEqual(store.getActiveSession(), original.sessions[1]);
	assert.deepEqual(store.readData().sessions[0].repetitionEntries, original.sessions[0].repetitionEntries);
	move(false);
	assert.deepEqual(store.getParticipationSummary('L23a'), summary);
	assert.deepEqual(mergeHistory([], store.readData().sessions), mergeHistory([], original.sessions));
});

test('stale, ambiguous and corrupt points are rejected before changing any data', () => {
	const item = mergeHistory([], [session()])[0];
	function reject(sessions, candidate) {
		const before = structuredClone(sessions);
		assert.throws(() => setParticipationUndone(sessions, candidate, true), /Mitarbeitseintrag/);
		assert.deepEqual(sessions, before);
	}
	for (const key of Object.keys(item)) {
		reject([session()], { ...item, [key]: typeof item[key] === 'number' ? item[key] + 1 : item[key] + 'x' });
	}
	reject([session(), session()], item);
	reject([session('s', [2, 2])], item);
	reject([{ ...session(), presentStudents: [{ id: 0, name: 'Ben' }] }], item);
	reject([{ ...session(), undoneParticipationEntries: session().participationEntries }], item);
	reject([{ ...session(), undoneParticipationEntries: {} }], item);
	reject([{ ...session(), undoneParticipationEntries: [null] }], item);
	for (const bad of [{ points: 0 }, { points: 7 }, { points: 1.5 }, { timestamp: '?' }, { sessionId: 'other' }, { id: '' }]) {
		const corrupt = session();
		Object.assign(corrupt.participationEntries[0], bad);
		reject([corrupt], participationEntry(corrupt, corrupt.participationEntries[0]));
	}
});
