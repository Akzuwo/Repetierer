if (process.isMainFrame && location.protocol === 'file:' && location.pathname.endsWith('/splash.html')) {
	window.addEventListener('DOMContentLoaded', () => {
		require('./splash.js');
	}, {once:true});
}
