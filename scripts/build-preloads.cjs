const path = require('node:path');
const root = path.resolve(__dirname, '..');
const destination = path.join(root, 'public', 'preloads');

// Sandboxed preload scripts have a restricted require(). Bundle local modules
// ahead of time and leave only Electron's built-in renderer API external.
function build(outdir = destination, testEntry) {
	for (const name of ['index','splash']) {
		const entry = path.join(root, 'public', name + '-preload.js');
		const source = testEntry ? testEntry(name) : {entryPoints:[entry]};
		require('esbuild').buildSync({
			...source, bundle:true, platform:'browser', format:'cjs', external:['electron'],
			outfile:path.join(outdir,name + '.cjs'), target:'es2022'
		});
	}
	return outdir;
}
module.exports = async () => build();
module.exports.build = build;
if (require.main === module) build();
