const fs = require('node:fs');
const path = require('node:path');

function writeFile(file, contents) {
	fs.mkdirSync(path.dirname(file), { recursive: true });
	const temporary = `${file}.${process.pid}.tmp`;
	try {
		fs.writeFileSync(temporary, contents, { mode: 0o600 });
		fs.renameSync(temporary, file);
	} finally {
		if (fs.existsSync(temporary)) fs.unlinkSync(temporary);
	}
}

function writeJson(file, data) {
	writeFile(file, JSON.stringify(data, null, 2));
}

module.exports = { writeFile, writeJson };
