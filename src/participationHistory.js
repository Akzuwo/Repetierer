function participationEntry(session, entry) {
	return {
		type: 'participation',
		id: `participation:${encodeURIComponent(session.id)}:${encodeURIComponent(entry.id)}`,
		sessionId: session.id,
		participationId: entry.id,
		createdAt: entry.timestamp,
		filePath: session.filePath,
		className: session.className,
		personId: entry.studentId,
		personName: entry.studentName,
		points: entry.points
	};
}

function mergeHistory(excelEntries, sessions) {
	const points = sessions.flatMap(session =>
		(session.participationEntries || []).map(entry => participationEntry(session, entry)));
	const time = entry => Date.parse(entry.createdAt) || 0;
	points.sort((a, b) => time(a) - time(b));

	// Keep the Excel journal in write order even if the system clock moved backwards.
	const combined = [];
	let next = 0;
	for (const entry of excelEntries) {
		while (next < points.length && time(points[next]) < time(entry)) combined.push(points[next++]);
		combined.push(entry);
	}
	return combined.concat(points.slice(next));
}

const hasText = value => typeof value === 'string' && value.trim() !== '';
const dated = entry => hasText(entry?.timestamp) && Number.isFinite(Date.parse(entry.timestamp));

function invalid() {
	throw new Error('Der Mitarbeitseintrag fehlt, ist nicht eindeutig oder wurde verändert. Öffne das Backup erneut.');
}

function setParticipationUndone(sessions, item, undone) {
	if (!Array.isArray(sessions) || typeof undone !== 'boolean' || !hasText(item?.sessionId) || !hasText(item.participationId)) invalid();
	const matches = sessions.filter(session => session?.id === item.sessionId);
	if (matches.length !== 1) invalid();
	const session = matches[0];
	const { participationEntries: active, undoneParticipationEntries: archived = [] } = session;
	if (!Array.isArray(active) || !Array.isArray(archived) || !active.every(dated) || !archived.every(dated)) invalid();
	const from = undone ? active : archived;
	const to = undone ? archived : active;
	const sameId = entry => entry?.id === item.participationId;
	const index = from.findIndex(sameId);
	if (index < 0 || index !== from.findLastIndex(sameId) || to.some(sameId)) invalid();

	const entry = from[index];
	const validStudentId = (Number.isSafeInteger(entry.studentId) && entry.studentId >= 0) || hasText(entry.studentId);
	if (!hasText(session.className) || (session.filePath !== undefined && !hasText(session.filePath)) ||
		entry.sessionId !== session.id || !hasText(entry.studentName) ||
		!validStudentId || !Number.isInteger(entry.points) || entry.points < 1 || entry.points > 6) invalid();
	if (session.presentStudents !== undefined) {
		if (!Array.isArray(session.presentStudents)) invalid();
		const roster = session.presentStudents.filter(person => person?.id === entry.studentId);
		if (roster.length !== 1 || roster[0].name !== entry.studentName) invalid();
	}
	const expected = participationEntry(session, entry);
	if (Object.keys(expected).some(key => expected[key] !== item[key])) invalid();

	// Validate before changing either array. Retain the complete original record for redo.
	const byTime = (a, b) => Date.parse(a.timestamp) - Date.parse(b.timestamp);
	const remaining = from.filter((_, i) => i !== index).sort(byTime);
	const moved = [...to, entry].sort(byTime);
	session.participationEntries = undone ? remaining : moved;
	session.undoneParticipationEntries = undone ? moved : remaining;
	return session;
}

module.exports = { participationEntry, mergeHistory, setParticipationUndone };
