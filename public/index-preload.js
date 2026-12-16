if (process.isMainFrame && location.protocol === 'file:' && location.pathname.endsWith('/index.html')) {
	window.addEventListener('DOMContentLoaded', () => {
		require('./crashReporter.js');
		require('./debugMode.js').install();
		require('./customSelect.js').initCustomSelects();
		require('./kristall/integration.js').initKristall();
		require('./uiMotion.js').initUiMotion();
		require('./renderProcess.js');
		require('./excelEditorPage.js').initExcelEditor();
		require('./jokerDateMigration.js');
		require('./homeworkPage.js');
		require('./settingsScope.js');
		require('./assessmentRenderer.js');
		require('./studentDossiers.js');
		require('./aiRenderer.js');
	}, {once:true});
}
