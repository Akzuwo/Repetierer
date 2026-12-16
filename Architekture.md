# Repetierer – Architektur

Stand: 17. November 2026. Diese Datei beschreibt den aktuellen Quellcode. Gestaltung: [DESIGN.md](DESIGN.md); Arbeitsregeln: [AGENTS.md](AGENTS.md).

## Laufzeit und Grenzen

Ab 7.1.0 startet `app.js --background-api` vor dem Desktop-Single-Instance-Lock einen separaten fensterlosen Lesedienst aus `src/localApi/`. Installation und Windows-Autostart verwenden denselben gepackten Einstieg. Globaler Schalter `localApiEnabled` (Standard aktiv) steuert Prozess und Autostart. Nur `127.0.0.1:17839`, Bearer-Zugriff, GET und gespeicherte Fachdateien; keine IPC-Schreibmodule. Endpunkte und Grenzen: [local-api.md](docs/local-api.md). Installerhook: `build/api-service.nsh`; dieser Auftrag erzeugt keinen Installer.

Die Lehrpersonen-App läuft als Windows-Electron-Anwendung mit einem rahmenlosen, transparenten Desktopfenster von 1100 × 800 Pixeln. `app.js` startet den separaten Splash, das Hauptfenster und den zustimmungsbasierten Updater. Entwicklerwerkzeuge und das Meldungs-Debug-Menü sind an die Debug-Flags gebunden. Fensterpräferenzen verwenden gegenwärtig `nodeIntegration: true` und `contextIsolation: false`: Renderer sind privilegierter Anwendungscode, kein Ort für ungeprüftes Fremd-HTML.

Hauptfenster und Splash starten mit `nodeIntegration: false`, `contextIsolation: true` und Sandbox. `scripts/build-preloads.cjs` bündelt die lokalen CommonJS-Module mit esbuild beim Entwicklungsstart und vor dem Packen. `public/index-preload.js` und `public/splash-preload.js` initialisieren nur das zugehörige lokale Hauptdokument. Die Seite hat keine Skripte und erhält weder Node- noch IPC-Objekte. Popupfenster und Navigation sind gesperrt. Die UI-Tests arbeiten in der isolierten Welt mit einem separaten temporären Testbundle.

Die Schülerumfrage unter `cloudflare/` ist eine getrennte Browseranwendung mit Worker/API und D1. Ihre mobile Bedienung ist kein Grund, die Electron-App für Smartphones umzubauen oder dort zu testen. Lokale UI-Arbeit veröffentlicht weder Cloudflare-Dienste noch Releases.

## Module und Datenfluss

Der Drawer-Unterbereich „Dokumentationen“ verwendet den bestehenden `setDrawerView`-/`uiMotion.changeDrawerView`-Ablauf. `src/documentation.js` registriert `documentation:export` mit einer festen Dokumentauswahl: `api` setzt `docs/local-api.md`, `docs/assessment-api.md`, `docs/mail-service.md` und `docs/versandtool.md` zu einer eigenständigen UTF-8-Markdown-Datei mit Appversion zusammen. Betreiber-/Testabschnitte werden ausgelassen; der Export liest keine Nutzerprofile oder Zugangsdaten. Diese drei Markdownquellen sind ausdrücklich in `build.files` enthalten, damit die Referenz auch offline aus dem App-Paket funktioniert. Nach dem nativen Speichern-Dialog wird nur das gewählte Ziel beschrieben; Abbruch erzeugt keine Datei, parallele Exportanfragen werden abgefangen. `manual` bleibt bis zur Erstellung ohne Exportdatei. `npm run test:documentation` prüft Inhalt, Paketfilter, Abbruch/Fehler/Konkurrenz und den echten Electron-IPC-/Dateiexport mit nativen Maus-/Tastatureingaben bei 1100 × 800 und 1440 × 900.

| Bereich | Dateien | Verantwortung |
| --- | --- | --- |
| Einstieg/Fenster | `app.js`, `public/splash.*` | Splash, Hauptfenster, Fensteraktionen, Updateereignisse |
| Hauptprozess | `src/mainProcess.js` | IPC, Dateiauswahl, Session- und Excelaktionen, Protokoll, Backup, Undo/Redo, Integration der Fachmodule |
| Hausaufgaben | `src/homework.js`, `public/homeworkPage.js` | Freiwillige Auswahl, Note/Datum, unveränderliches Notengewicht, Joker, Migration und Undo/Redo |
| Einstellungen | `src/storage.js`, `public/settingsScope.js` | Globale Optionen und lokale Regeln pro Datei/Klasse |
| Repetition | `src/program.js`, `src/repetitionTimer.js` | Personenauswahl, Gewichtung, Joker/Wiggers-Regel, Noten, Auswahl-Token und Zeitmessung |
| Excel | `src/excelReader.js`, `src/jokerDates.js` | Arbeitsmappen lesen/schreiben, Klassen, Datumsspalten, Migrationsplan und Sicherung |
| Lokale Daten | `src/storage.js`, `src/teachingSessions.js`, `src/atomicFile.js` | Einstellungen, Backup/Warteschlange, Protokoll, Unterrichtssessions und atomarer Dateiaustausch |
| Wiederherstellung | `public/backupDialog.js`, `src/backupRestore.js`, `src/restoreJournal.js`, `src/participationHistory.js` | Gemeinsame Historie, Vorschau, Rücknahme und Dateiwiederherstellung |
| Statistik | `src/classStats.js` | Klassenwerte und durchschnittliche Repetitionsdauer |
| Mitmachnote | `src/assessment/*` | Runden, Antworten, Zuordnung, Lehrerbewertung, API, Versand und Konfiguration |
| Lokale KI | `src/ai/*` | Ollama, begrenzte Werkzeuge, Validierung, Bestätigung vor Schreibaktionen |
| Seiten | `public/renderProcess.js`, `assessmentRenderer.js`, `excelEditorPage.js`, `aiRenderer.js` | Lebende DOM-Ansichten, Zustände, Benutzeraktionen und IPC-Ergebnisse |
| Darstellung | `public/kristall/*`, `uiMotion.js`, `scrollEffects.js`, `customSelect.js` | Kristall-Shader, native Eingaben, Seiten/Dialogbewegung, Scrollbewegung, Dropdowns |
| Meldungen | `src/notificationPolicy.js`, `src/notifications.js`, `public/notifications.js` | Normalisierung, Dauer, Hauptprozesszustellung und eine gemeinsame sichtbare Anzeige |
| Debug | `src/debugFlags.js`, `src/debugUpdate.js`, `public/debugMode.js`, `src/assessment/debugMail.js` | Meldungen, Updatevorschau, Neustartsimulation und SMTP-Testmail nur mit Debug-Flag |

Eine typische Schreibaktion läuft von einem nativen Button über IPC und das Fachmodul zum jeweiligen Speicher. Erst das bestätigte Ergebnis verändert den sichtbaren Abschlusszustand. Ein lokal gesicherter, noch nicht nach Excel geschriebener Eintrag erzeugt eine Warnung; er darf keine erfolgreiche Excel-Speicherung vortäuschen. Der Exceleditor bearbeitet eine explizit angegebene Klasse mit Anfrage-ID und setzt dafür keine aktive Repetitionsklasse voraus.

## Persistenz und Migration

Die Einstellungen speichern über `public/settingsScope.js` jedes native Inputereignis als einzelnen geänderten Schlüssel mit Datei-/Klassenkontext und Anfrage-ID. `saveScopedSettings` verändert nur betroffene globale Werte bzw. die gewählte Klassenkonfiguration. Es gibt keine Entwurfs-/Speichern-/Verwerfen-Phase mehr. `settings-saved` bestätigt die dauerhafte Speicherung, aktualisiert das laufende Verhalten und erzeugt für Liveänderungen keine Erfolgsmeldung. Fehlerantworten rollen nur das noch angezeigte betroffene Feld zurück; ein späterer Klassenwechsel wird nicht überschrieben. `settings.json` wird über eine temporäre Datei und atomisches Umbenennen ersetzt. Globale Slideränderungen löschen keine Wiggers-Sperren und starten den API-Dienst nicht neu.

`src/assessment/healthMonitor.js` prüft die vorhandene Cloudanmeldung nach `app.whenReady()` und danach alle fünf Minuten im Hauptprozess. Der Timer ist damit unabhängig von Renderer-Drosselung oder minimierten Fenstern. Die Prüfung liest authentifiziert `/teacher/me` und die Mailfähigkeiten, sendet keine E-Mail und fällt bei Auth-/Netzfehlern nicht auf SMTP zurück. Gleichzeitig angeforderte Prüfungen teilen einen Durchlauf; Statusabfragen in den Einstellungen lesen den Cache. Import oder Entfernen einer Konfiguration invalidiert ihn und fordert sofort eine neue Prüfung an. Überholte laufende Ergebnisse werden verworfen, Durchläufe überlappen nicht. `assessment:health-changed` aktualisiert die Ansicht auch bei geschlossenen Einstellungen; beim Appende endet der Timer. Die bisherigen Test-IPC-Endpunkte bleiben kompatibel verfügbar, ihre Buttons wurden entfernt. Bei Cloudversand sind alle SMTP-Aktionen und lokalen Limit-Regler verborgen, bei unklarer Verbindung bleiben sie gesperrt. Der bisherige Cloud-Konfigurations-Entfernen-Endpunkt bleibt erhalten; sein Button steht nun am Ende des globalen Einstellungsbereichs.

`storage.getPaths()` legt die Daten unter Electrons `userData` ab:

| Datei | Inhalt |
| --- | --- |
| `settings.json` | Appoptionen, zuletzt verwendete Daten und unter anderem `notificationDurationSeconds` |
| `backup.json` | Änderungsverlauf und ausstehende Exceländerungen |
| `backup-versions/stand-*.xlsx` | Lokale Kopien der vollständigen Arbeitsmappe für bis zu 100 bestätigte Excel-Stände und ein Wechselplatz |
| `migrations.json` | Migrationsstatus |
| `repetierer.log` | Anwendungsprotokoll |
| `unterrichtssessions.json` | Anwesenheitsschnappschüsse, Mitarbeit und Repetitionseinträge |
| `mitmachnoten.json` | Beurteilungsrunden, Antworten, Bewertungen und Versandstatus |
| `repetierer.env`, altes `brevo-smtp.env` | Lokale Integrationskonfiguration; sensible Werte über den Betriebssystem-Schlüsselspeicher |

Die eigentliche Exceldatei bleibt am gewählten Pfad. `Excel Template.xlsx` enthält auf den Klassenblättern sechs Joker-Datumsspalten ab Q; die gemeinsame Spaltenlogik erweitert den Block bei Bedarf ohne eigene Spalten zu überschreiben. Alte Dateien erhalten eine ausdrückliche Migrationsvorschau mit optionalem Start und Sicherungskopie. Geänderte oder gesperrte Quellen werden nicht blind überschrieben. Nicht vorhandene historische Joker-Daten werden nicht erfunden.

Repetitionsdauer beginnt nach dem Roulette beim bereitstehenden Namen. Sie wird vor dem Excel-I/O eingefroren und mit dem Verlauf gespeichert. Der Durchschnitt berücksichtigt passende, akzeptierte Noteneinträge mit bekannter Dauer; Altbestände ohne Zeitwert werden nicht als null Sekunden gerechnet.

## Backup und Wiederherstellung

`get-backup` kombiniert den Excel-Verlauf mit den aktiven Mitarbeitseinträgen aus `unterrichtssessions.json` nach Zeit und zeigt die letzten 100 Einträge. Auch ältere Sessions werden beim Lesen berücksichtigt. Mitarbeit wird über Session- und Eintrags-ID zugeordnet. `backup:undo-participation` verschiebt genau eine geprüfte Bewertung in `undoneParticipationEntries`. Wiederholen führt sie mit den ursprünglichen Werten zurück. Auswertung, Schülerakten und KI lesen die aktiven Einträge. Neue Mitarbeit aus der Oberfläche oder der bestätigten KI-Aktion erscheint auch im Sitzungsprotokoll und im Undo-/Redo-Verlauf.

`backup:preview` löst die Eintrags-ID für die geladene Datei auf. `backup:restore` prüft vor dem Schreiben erneut Datei, Verlauf, laufende Session und Excel-Zugriffe. Der Zielstand schliesst den ausgewählten Eintrag ein. Spätere bestätigte Einträge derselben Datei verlassen den aktiven Verlauf. Die betroffenen Excel-Einträge bleiben in `backup.json` unter `restorations` erhalten. Repetitions- und Hausaufgabeneinträge mit stabiler ID werden im Sessionprotokoll als zurückgenommen markiert. Anwesenheit und Beurteilungsrunden bleiben erhalten.

Neue bestätigte Excel-Schreibvorgänge sichern die Datei mit SHA-256-Prüfsumme im lokalen Profil. Bei einer gemeinsam geschriebenen Warteschlange gibt es höchstens eine vollständige Version für den Schlussstand. Für frühere Einträge und Mitarbeitspunkte ohne eigene Excel-Kopie prüft `restoreJournal` die späteren protokollierten Änderungen rückwärts in einer isolierten Arbeitsmappe. Es prüft Klasse, Person, Werte, Daten und zugehörige Joker. Manuelle Änderungen ausserhalb des Verlaufs lassen sich so nicht rekonstruieren. Bei Konflikten oder offenen Excel-Änderungen dieser Datei bricht der Vorgang ab.

Vor dem Excel-Austausch wird im selben Ordner eine unveränderte Kopie `*.vor-wiederherstellung-*.xlsx` erstellt. Temporäre Dateien werden neben den jeweiligen Zielen geschrieben und Excel zuletzt ersetzt. Schlägt das Umbenennen fehl, werden bereits ersetzte Profildateien zurückgesetzt. Reine Punkteänderungen schreiben ausschliesslich die Sessiondatei. `npm run test:backup` prüft Logik und beide Desktopabläufe mit temporären Profilen.

## Benachrichtigungen

Renderer initialisieren die gemeinsame Anzeige einmal in `renderProcess.js`. Andere Module importieren dieselbe Fassade:

```js
const notify = require('./notifications'); // innerhalb public/
notify.error('Die Datei konnte nicht gespeichert werden.');
notify.warning('Excel ist geöffnet.', {title: 'Speichern ausstehend'});
notify.info('Der Export wird vorbereitet.', {key: 'export'});
notify.success('Die Datei wurde gespeichert.', {title: 'Export', key: 'export'});
```

Im Renderer sind auch `window.notify` und `window.Notifications` verfügbar; `notify.Error(text)` ist ein Alias. Der native JavaScript-Konstruktor `Error` bleibt unverändert. Ein gleicher `key` aktualisiert eine vorhandene Meldung und startet ihre Dauer neu. Leerer Text wird ignoriert; Texte werden über `textContent` ausgegeben. Die Policy begrenzt die Dauer auf 2–8 Sekunden, Standard 6, sowie die Anzeige auf drei Meldungen.

Der Hauptprozess verwendet `require('./src/notifications')` ab dem App-Einstieg beziehungsweise `require('./notifications')` innerhalb `src/`. `app.js` registriert das Hauptfenster vor `loadFile`. Meldungen vor dem Laden werden begrenzt gepuffert und über `ui:notification` zugestellt. `options.target` kann ein konkretes Fenster/WebContents angeben. Die gespeicherte Dauer wird beim Erzeugen übernommen; Settingsereignisse aktualisieren den Renderer.

Die Anzeige ist ein nicht blockierendes manuelles Popover der obersten Ebene. Eine einzige lokale transparente Zeichenfläche zeichnet bis zu drei farbige Linsen mit demselben Shader wie die App. Es gibt keinen Kontext pro Meldung und keine dauerhafte Animationsschleife. Beim WebGL-Ausfall greift das CSS-Material. Timer, GSAP-Bewegung, Entfernen alter Karten und Lebenszyklus werden zentral verwaltet. Reduzierte Bewegung beendet laufende Bewegungen sauber.

`showUpdatePanel` ist ein Kompatibilitätsadapter für ältere Aufrufer: passive Meldungen gehen an das neue System; eine Updatefreigabe bleibt ein Aktionsdialog. Fachliche Entscheidungen, KI-Änderungsbestätigungen, Migrationsvorschauen sowie dauerhafte Lade-/Konfigurationszustände sind keine wegzutimernden Benachrichtigungen.

## Integrationen und Sicherheit

`src/assessment/mailService.js` wählt anhand des authentifizierten Capability-Endpunkts Cloudmail oder lokales SMTP. Nur ein ausdrücklich nicht eingerichteter bzw. eindeutig alter Server erlaubt SMTP. Cloudflare verwendet ein Brevo-HTTPS-Secret und eine atomare gemeinsame D1-Quote von 200 pro UTC-Tag. Persistierte Versand-UUIDs verhindern Doppelversand durch Wiederholung. SMTP-Daten bleiben lokal erhalten; neue Cloudpakete exportieren sie nicht. Eigenes SMTP verwendet `localMailDailyLimit` und `smtp-mail-usage.json`. Details: [mail-service.md](docs/mail-service.md).

`src/assessment/deadlinePolicy.js` prüft echte Kalendertage und das Tagesende in Europe/Zurich gegen die API-Grenze von 90 Tagen, bevor eine Runde lokal angelegt wird. `assessment:reopen-round` veröffentlicht einen korrigierten Entwurf oder ruft den besitzgeschützten Worker-Endpunkt `POST /api/teacher/rounds/:id/reopen` mit einer neuen Frist auf. Erst der bestätigte API-Erfolg ändert Frist und Status lokal. Wiederöffnen behält Antworten und Duplikatsperren; die Aufbewahrung wird ab der ausdrücklichen Wiederöffnung auf 90 Tage gesetzt. Bereits endgültig gelöschte Online-Runden können nicht wieder geöffnet werden. Für diesen Endpunkt ist die Veröffentlichung des geänderten Workers nötig; ein App-Build veröffentlicht die API nicht.

`src/assessment/autoSync.js` startet im Hauptprozess einen 30-Sekunden-Timer für veröffentlichte offene und geschlossene Runden der aktuellen Exceldatei. Ausstehende Entwürfe werden nicht ungefragt veröffentlicht. Manuelle Synchronisierung, Schliessen, Wiederöffnen und Löschen teilen eine Warteschlange pro Datei/Klasse/Runde. Langsame Durchläufe überlappen nicht; nach Fehlern erfolgt ein neuer Versuch im nächsten Takt. `assessment:auto-synced` aktualisiert die sichtbare Übersicht, ohne Lehrerentwürfe oder fokussierte Eingaben zu ersetzen. Der Timer endet beim Beenden der App.

`src/ai/integration.js` verbindet den Ollama-Dienst mit dem persistierten Schalter `aiIntegrationEnabled` (Altbestände bleiben kompatibel aktiv). Entfernen deaktiviert Statuszugriffe, Chat und Schreibbestätigungen und verwirft ausstehende Bestätigungen, ohne Ollama oder Modelle zu deinstallieren. Die neue Einrichtung setzt den Schalter erst nach Erfolg zurück. Die Erklärung `ai-info-modal` wird vor dem Einrichten und über die Einstellungs-Hilfe verwendet. `ai:setup` verlangt eine bestätigte Freigabe. Andere Einstellungen überschreiben diesen Integrationsschalter nicht.

Cloudflare-API-Zugang und Brevo SMTP können gemeinsam als `.repetierer` exportiert/importiert werden. Das portable Paket enthält Zugangsdaten; Quellen und bestehende Konfiguration werden bei fehlgeschlagener Prüfung erhalten. Lokale Zugangsdaten nutzen `safeStorage`. Absender von Resultatmails ist fest `Philosophie Mündlich beurteilung <no-reply@akzuwo.ch>`; SMTP-Anmeldung und sichtbare Absenderidentität sind getrennt.

Die KI arbeitet lokal über Ollama. Werkzeuge erhalten geprüfte Argumente und begrenzten Kontext; Schreibaktionen benötigen eine konkrete Änderungsbestätigung. Die Zeichenanimation einer bereits erhaltenen KI-Antwort ist kein Netzwerkstreaming.

## Prüfung und Lieferung

`npm run test:integrations` prüft Datumsgrenzen, Sync-Warteschlange und KI-Sperre sowie native Desktopaktionen für Erklärung, Entfernen, erneute Einrichtung und Wiederöffnen. Der lokale Cloudflare-E2E-Test prüft zusätzlich eine echte automatische Übernahme nach 30 Sekunden und eine verspätete Schülerabgabe nach der Wiederöffnung über echte IPC, Worker und lokales D1. Er verwendet ausschliesslich synthetische Daten und veröffentlicht nichts.

`npm run test:notifications` prüft Policy, Persistenz, Hauptprozesspuffer und die echte Electron-Anzeige. `npm run test:ui`, `npm run test:debug` und `npm run test:kristall` prüfen Desktopabläufe, Simulation und Optik. Für eine Appänderung ohne Browserumfrage werden die Node-Tests ohne `test/cloudflareE2E.test.js` ausgeführt; die getrennte Umfrage hat die privaten lokalen Backendtests und eine private Worker-Buildprüfung.

UI-Harnesses verwenden temporäre Benutzerdaten. `REPETIERER_DEV_USER_DATA` erlaubt auch beim Entwicklungsstart ein getrenntes Verzeichnis. Für Electron-Prüfungen muss `ELECTRON_RUN_AS_NODE` entfernt sein. Renderer-/IPC-Fehler und reale Eingaben prüfen, nicht allein programmatische Klicks.

Das Debug-Menü verwendet für seine drei Meldungsbuttons direkt `public/notifications.js`; es ersetzt keine IPC-Methoden und spielt keine Demo-Arbeitsmappe ein. Zusätzlich führt `debug-update-show` zur Updatevorschau oder zur vollständigen Simulation. `src/debugUpdate.js` verwaltet Zustimmung, Abbruch, Fortschritt und Doppelklicks; der reale Updater wird umgangen. Ein separater Marker `debug-update-state.json` im Nutzerprofil überlebt `app.relaunch()` / `app.exit(0)`. Nach dem Start wird er konsumiert, der neue Prozess meldet Erfolg und schreibt `debug-update-completed.json` mit alter/neuer PID. Der produktive `update-state.json` bleibt unberührt.

`debug:send-test-mail` prüft das Debug-Flag auch im Hauptprozess. Es baut aus erfundenen Daten mit `buildResultMessage` die produktive Text-/HTML-Mail und sendet sie über den bestehenden SMTP-Adapter an genau eine validierte Adresse. Weder Arbeitsmappe noch Beurteilungs-/Versandstatus werden verändert. Der UI-Test fängt Nodemailer lokal ab und prüft Erfolg, Authentifizierungsfehler und die Sperre ohne Debug-Flag; keine echte Mail wird zu Testzwecken versendet. Alte gespeicherte Szenarioschlüssel werden weiterhin entfernt.

`npm run test:debug:exe` kopiert die vorhandene Windows-Laufzeit aus `builds/win-unpacked` in ein temporäres Verzeichnis, integriert den aktuellen Quellstand und setzt vor der Initialisierung ein temporäres Nutzerprofil. Es erstellt keinen Installer und verändert keine vorhandenen Builds. Native Mausklicks wählen Meldungen und Update-Simulation. Nach dem Neustart wird eine neue native PID im selben temporären Profil nachgewiesen. Auch Hamburger/X in beide Richtungen, Unterbrechungen, Reduced Motion sowie getrennte Version/Build-Anzeige werden geprüft. Weitere Kriterien sind die sichtbare Meldung innerhalb der Fenstergrenzen, unverdeckter Hauptinhalt und eine ausgeblendete Repetition ohne Session. `node scripts/debug-exe-check.cjs --baseline` prüft stattdessen den alten gepackten App-Code. Die EXE verwendet `--debug-mode`, da `--debug` vor dem App-Start von Electron abgefangen wird. `REPETIERER_DEBUG_VISIBLE=1` aktiviert auch beim regulären Debug-Test ein sichtbares Fenster.

Alte Builds werden nie gelöscht. Installer und Veröffentlichung erfolgen ausschliesslich auf ausdrücklichen Auftrag. Eine Quellcodeprüfung ist kein Nachweis eines neu gebauten Installers oder eines echten Mailversands.

`ai-info-btn` wird vom Kristall-Surface-Controller ausdrücklich ausgenommen. Die CSS-Darstellung enthält nur das Fragezeichen mit Hover-Glow und Tastaturfokus. Die Meldungsicons werden mit `align-items:center` und ohne oberen Versatz in der gesamten Karte zentriert. `scripts/export-app-icon.cjs` exportiert die freigestellte PNG in zehn PNG-basierte 32-Bit-ICO-Grössen; die Brandingtests dekodieren die Alpha-Pixel jeder Grösse. Originale und Bearbeitungsnotiz bleiben unter `design-reference/branding-before-transparency-2026-11-09/`.

## Öffentlicher Repository-Umfang

Der Umfrage-Worker, die Weboberfläche, die D1-Migrationen, ein lokaler Integrationstest und die Beispielkonfiguration unter `cloudflare/` sind öffentlich. Produktive Konfiguration, Datenbanken, Betreiberskripte und private Tests bleiben lokal. `npm run test:repository` prüft die Dateinamen und Blob-Inhalte des tatsächlichen Git-Index. Die Veröffentlichung des Quellcodes aktualisiert den laufenden Worker nicht.


## Version und Buildidentität

`package.json` hält `version` (Semver, aktuell 7.0.0) unabhängig von `buildNumber` (28) und `buildDate` (09112026). `src/buildInfo.js` liest diese gespeicherten Werte ohne neues Startdatum und erzeugt die Anzeige `28.09112026`. `get-version` liefert Version und Buildinformationen getrennt; beide sind auch ausserhalb des Debug-Modus im Drawer sichtbar. Der Release-Plan übergibt Buildnummer und Datum per `extraMetadata` an beide Builder-Schritte und verwendet sie im Installer-Dateinamen. Das Datum wird einmal beim Bauen in Europe/Zurich ermittelt. `build-local.ps1` zählt von der höheren lokalen/Paketnummer weiter und speichert den Zähler erst nach Erfolg. Eine Prüfung des Argumentplans erstellt keinen Installer. `test/debugTools.test.js` prüft diese Regeln sowie die Update-Zustände und Testmail-Vorlage.


## Hausaufgaben und lokale Klassenregeln

`settings.json.classSettings` ordnet Klassenregeln über den kanonischen Dateipfad und Klassennamen zu. Alle Regeln bleiben im App-Profil. `getClassSettings` übernimmt bisherige flache Einstellungen als Vorgaben, bis eine Klasse eigene Werte erhält. `saveScopedSettings` speichert globale Werte und die ausgewählten Klassenwerte zusammen, ohne andere Klassen, KI-Freigaben oder Noten zu verändern. Wiggers-Sperren bleiben pro Datei/Klasse/Person getrennt; Deaktivieren entfernt nur die Sperren der betroffenen Klasse. `get-ui-settings` und Klassenwechsel liefern die effektiven Regeln. Die Auswahl im Einstellungsfenster wechselt keine Session. Ein geänderter Dateikontext wird vor dem Speichern zurückgewiesen.

Klassenspezifisch: `extraJokerAfterThreeGrades`, Nachtragen (Migrationsstatus pro Klasse), `probabilityDecreaseFactor`, `boostNeverSelected`, `neverSelectedBoostFactor`, `wiggersRuleEnabled`, `wiggersRuleDurationMinutes`, `homeworkEnabled` (true), `homeworkJokerThreshold` (2) und `homeworkWeight` (1.2). Global: Theme/visuelle Effekte, Meldungsdauer, KI und API-/SMTP-Integration. Historisch abgeschlossene dateiweite Joker-Nachträge bleiben als abgeschlossen erhalten; neue Nachträge betreffen ausschliesslich die ausgewählte Klasse.

Hausaufgaben sind eigenständige Einträge vom Typ `homework`. Bei `homework:save` sendet der Renderer Session, Person und Note. `program.saveHomework` setzt für neue Einträge immer `voluntary: true`. `homework.history` und `pendingPresentation` behandeln auch alte und ausstehende Vorführungen als freiwillig. Bestehende Dateien werden dafür nicht umgeschrieben. Die Auswahl verwendet alle anwesenden Schüler, auch nach sechs Repetitionen. Neue Sessions halten auch ihren Dateipfad fest. Der Hauptprozess prüft Session, Datei, Klasse, Anwesenheit, Notenbereich und Aktivierung; eine laufende Session darf keine Hausaufgabennote in eine andere Datei schreiben. Jede zweite abgeschlossene Vorführung vergibt standardmässig einen Joker; Schwelle und Gewicht kommen aus den effektiven Klassenregeln. Das zum Zeitpunkt der Bewertung verwendete Gewicht ist Teil des Noteneintrags und bleibt bei späteren Einstellungsänderungen erhalten. Repetitionswahrscheinlichkeit und ihre sechs Notenplätze werden nicht durch Hausaufgaben verändert.

`homework:status` liefert die gemeinsame Vorschau aller Klassen der geladenen Datei. `homework:prepare` verlangt den Dateifingerabdruck, prüft Dateisperren, erstellt eine unveränderte Sicherung, schreibt/prüft eine temporäre Datei und ersetzt die Quelle erst nach erneutem Fingerabdruck-/Sperrtest. Die Erweiterung hängt hinter vorhandenen eigenen Spalten an. Rechts stehen eine gewichtete Gesamt-/gerundete Note und sechs anfängliche Noten-/Datumspaare. Weitere Plätze werden ohne feste Obergrenze angehängt. Verborgene Spalten halten das historische Gewicht und eine stabile Eintragskennung samt bereits vergebenem Jokerbonus. Das sind Daten einzelner Bewertungen, keine Klassenregeln; leere Plätze enthalten weder Gewicht noch Konfiguration. Die ursprünglichen Repetitionsformeln bleiben erhalten. Die mitgelieferte Vorlage enthält diesen Bereich bereits auf allen drei Klassenblättern.

Gesamtwert: `(Summe Repetitionsnoten + Summe Hausaufgabennote × gespeichertes Gewicht) / (Anzahl Repetitionsnoten + Summe gespeicherter Hausaufgabengewichte)`. Leere Noten zählen nicht als null. Eigene Spalten und Joker-Daten bleiben erhalten. Die Statistik nennt die gewichtete Herkunft ihres Notendurchschnitts. Schülerhistorien liefern Hausaufgabennoten getrennt.

Backup, ausstehende Exceländerungen, Undo/Redo und Sessionprotokoll unterstützen `homework`. `homeworkId` bleibt auch bei neuen Backup-/Warteschlangen-IDs stabil und verhindert doppeltes Nachschreiben und Jokervergabe. Ausstehende Einträge zählen für die nächste Joker-Schwelle. Nach erfolgreichem Nachschreiben werden Backup-/Undo-Status aktualisiert. Undo entfernt Note, Datum und den zugehörigen Bonus; Redo stellt denselben Eintrag wieder her. Personen werden vor dem Nachschreiben mit ihrer Excelzeile abgeglichen; beim Umordnen im Editor bewegen sich Noten, Daten und Kennungen gemeinsam.

`npm run test:homework` prüft Regeln, gewichtete Werte, Erweiterung, Sicherung, Dateisperren, Warteschlange, idempotentes Nachschreiben, Undo/Redo, Umordnen und die gelieferte Vorlage. Der native Desktoptest durchläuft zwei benotete Vorführungen, Joker, die Klassenumschaltung sowie die Trennung globaler/Klassenoptionen. `test:ui`, `test:kristall` und `--settings-sliders` ergänzen die bestehenden Prüfungen.


Die Einstellungsnavigation `#settings-navdock` liegt links im zweispaltigen `settings-layout`. Sie verwendet denselben Kristallrenderer und LiquidMarker wie das Session-Dock. Nur der rechte Inhaltsbereich scrollt; die Klassenauswahl bleibt im Dock. `get-settings` wählt ausschliesslich die aktive Sessionklasse derselben Datei vor. Ohne Session bleibt die Auswahl leer; eine explizite Dropdownwahl wird unabhängig von der aktiven Session geladen.

Das Einstellungsdock hebt die geerbte Electron-Ziehregion explizit mit `app-region: no-drag` auf. `settingsScope.js` und `homeworkPage.js` sind Teil der EXE-Dateiliste; `test/rendererPackaging.test.js` prüft alle lokalen Renderer-Einstiegsmodule gegen diese Liste.

## Abhängigkeiten (13. November 2026)

Electron 45, Electron Builder 26, Nodemailer 10 und ExcelJS 4.4 sind auf die aktuellen npm-Versionen aktualisiert. Tailwind 4 nutzt die separate CLI und explizite Theme-/Utilities-Imports ohne Preflight, um die bestehende Kristallgestaltung zu erhalten. Der Icon-Schritt lädt den benannten ESM-Export von rcedit bei Bedarf. Unbenutzte direkte Abhängigkeiten electron-packager, autoprefixer und postcss entfallen. Node 22.19+ oder 24.6+ ist erforderlich; der Release-Workflow verwendet Node 24.

Gezielte npm-Overrides schliessen bekannte Lücken in brace-expansion 1, den Minimatch-Versionen von app-builder-lib/@electron/universal und UUID von ExcelJS. Der Packagingtest verwendet den tatsächlichen FileMatcher des Builders, die Exceltests prüfen Lesen/Schreiben und die öffentliche Suite die Mailvorlagen. Installierte Versionen sind im Lockfile festgeschrieben.

`node scripts/ui-polish-smoke.js --settings-page` prüft die Einstellungsseite separat. Die Animationsprüfung wartet auf den IPC-getriebenen Seitenstart und liest eine definierte Eingangsposition der tatsächlich gestarteten GSAP-Timeline; Reduced-Motion-Prüfungen warten auf die asynchrone Medienänderung.

Der gemeinsame Kristalltakt beendet `animateFor` bei reduzierter Bewegung unmittelbar. Auch nachträgliche Neuzeichnungen dürfen keinen neuen Animationsframe einplanen; die Kristallprüfung sichert dies ab.

## Lokale Build-Downloads und Zertifikate

`build-local.ps1` aktiviert `NODE_USE_SYSTEM_CA=1` vor allen Node-/npm-Aufrufen und stellt den vorherigen Prozesswert auch bei Fehlern wieder her. Der Release-Helfer setzt denselben Wert fuer seine Builder-Unterprozesse, auch beim direkten Aufruf. Dadurch verwenden HTTPS-Downloads zusaetzlich den Windows-Zertifikatsspeicher; TLS-Pruefung und vorhandene CA-Konfigurationen bleiben aktiv. Erforderlich ist Node 22.19+ oder 24.6+; eine fruehe Versionspruefung gibt andernfalls einen konkreten Hinweis. Buildzaehler und alte Builds bleiben bei Fehlern erhalten. Die Build-Skripttests verwenden eine temporaere Fixture und ersetzen ausschliesslich Installer-Aufrufe durch kontrollierte Stubs.

## Hausaufgabenansicht und gemeinsame Erweiterung (13. November 2026)

Hausaufgaben verwendet dieselben CSS-Regeln für Schülerliste und Repetitionskarte wie Mitarbeit beziehungsweise Repetition. Die Auswahl bleibt ohne umgebende Glasfläche; die Notenansicht verwendet den gemeinsamen Header, Werkzeugzeile, Namensbereich und Notenleiste. Nach bestätigter Note führt der gemeinsame Seitenwechsel zurück in die Liste. Undo/Redo behalten ihre bestehende Sitzungshistorie.

Kategorienwechsel zeigen unmittelbar das gewählte Panel; der vorhandene LiquidMarker gleitet unabhängig davon im festen Dock. Der äussere Seitenwechsel beim Öffnen/Schliessen der Einstellungen bleibt in `uiMotion`.

`getHomeworkStatus` und `migrate_homework` arbeiten auf allen Repetierer-Klassenblättern der Datei. Ein gemeinsamer Fingerabdruck, eine unveränderte Sicherung und eine atomare Ersetzung gelten für die gesamte Erweiterung. Bereits vorhandene Hausaufgabenspalten und Einträge werden übernommen; fremde Blätter bleiben erhalten. Die Vorschau besteht aus normalen Absätzen ohne Listensymbole. Klassenregeln bleiben unabhängig von den gemeinsamen Datenspalten ausschliesslich im App-Profil.

## Mitmachnoten und Schliessen mit laufender Session (13. November 2026)

`assessmentRenderer.js` öffnet zuerst `#assessment-class-picker`. Die Ansicht nutzt die Klassen der geladenen Datei, das Raster `.session-class-list` und die Dateiaktionen des Sessionstarts. Nur die Auswahl für die Beurteilungen ändert sich. Eine laufende Session bleibt davon unabhängig. Nach der Auswahl lädt `assessment:get-overview` die Runden der gewählten Klasse.

`#assessment-add-round-btn` liegt ausserhalb des scrollenden Inhalts und öffnet `#assessment-create-modal` nur in der Rundenübersicht. `uiMotion.bindDialogControls` steuert Tab, Escape und Klicks auf den Hintergrund für diesen Dialog und den E-Mail-Dialog der Schülerakte. Während `assessment:create-round` läuft, sperrt der Renderer Abbruch und Mehrfachübermittlung. Bei Fehlern bleiben die Eingaben erhalten. `test:assessment` vergleicht die Klassenauswahl mit dem Sessionstart und prüft die Position des Plusbuttons, Tastaturbedienung, Abbruch, Fristen und Doppelklicks.

Die Rundenübersicht öffnet Schüler über native Buttons. Lehrerentwürfe werden pro Datei/Klasse/Runde/Schüler im Renderer gehalten und erst nach bestätigtem Speichern verworfen. Unberührte Slider bleiben unbewertet. Anfragezähler verhindern, dass verspätete Antworten nach einem Klassen- oder Seitenwechsel die aktuelle Ansicht ersetzen. Die Hintergrundsynchronisation bleibt vom expliziten Speichern getrennt.

`assessment:points` berechnet mit `participationForClass` aus allen lokalen Unterrichtssessions der aktuellen Datei und Klasse die Punkte für die ganze Klasse. Die Ansicht benötigt keine Online-Runde.

`assessment:personal-links` erzeugt in `personalInvitations.js` pro Runde und stabiler Schüler-ID einen HMAC-SHA-256-Code. Nur der Hash und die Rundenzuordnung werden für die Einladung auf dem Server registriert. Der lokale Store ordnet Antworten anhand dieses Hashes vor dem Namensvergleich zu. Unbekannte Hashes bleiben unzugeordnet. `assessment:copy-personal-links` schreibt das [Austauschformat](docs/versandtool.md) ohne Adressen in die Zwischenablage. Die Schülerumfrage liest die vorausgefüllte Adresse aus dem Fragment und entfernt sie aus der Adressleiste. Eine Übernahme erfolgt nach Abgabe und Synchronisation.

`assessment:send-invitations` prüft Klasse, Runde, Vorschau und eindeutige SLUZ-Adressen im Hauptprozess. Erst die Bestätigung löst Einzelmails über den bestehenden Maildienst aus. Der Versandstatus pro Person und Runde ist von Resultatmails getrennt. Unklare oder bereits gesendete Aufträge werden übersprungen. Der externe Versand meldet keinen Status zurück.

`assessment:copy-invitation-link` ermittelt den bestehenden Rundenlink im Hauptprozess und schreibt ausschliesslich die URL über die asynchrone Electron-Zwischenablage. Der Renderer bestätigt erst nach dem IPC-Ergebnis. Die bisherigen Mail-Kopierfelder entfallen. Auch Logkopien nutzen einen Hauptprozessaufruf. `test:assessment` durchläuft den echten IPC-/Speicherweg mit isoliertem HTTPS-Transport und prüft Erstellen, Link, Entwürfe, Speichern, Sync, Wiederöffnen und Fehlerbehandlung im Desktopfenster.

`src/sessionCloseGuard.js` schützt Hauptfenster, nativen Fensterschluss und `before-quit`. Jede Anfrage ist an Fenster, zufällige Anfragekennung und Session gebunden. Der Renderer durchläuft den gemeinsamen Beendigungsablauf. Eine Bestätigung kann die App erst schliessen, wenn keine Session mehr aktiv ist; wiederholte Schliessversuche verwenden dieselbe Anfrage und werden im Renderer dedupliziert. Abbrechen entfernt die Anfrage. Ohne aktive Session schliesst die App direkt. Auto-Sync stoppt weiterhin erst bei `will-quit`. `test:session-close` prüft die echte App mit temporärer Exceldatei einschliesslich Notenspeicherung und tatsächlich beendetem Sessiondatensatz.

Die Online-Umfrage ist ein separat veröffentlichter Dienst. Der frühere Serverstand vom 13. Oktober unterstützte das Wiederöffnen noch nicht. Nach ausdrücklicher Freigabe wurde der getestete Stand am 13. November für beide bestehenden Umfragepfade veröffentlicht; synthetische Live-Runden bestätigten Schliessen, Wiederöffnen, verspätete Abgabe und Erhalt vorheriger Antworten. Die Prüfrunden wurden entfernt; private Betreiberdateien bleiben unversioniert.

## GitHub-Release-Notizen

Der Release-Workflow erzeugt `release_notes.md` ausschliesslich aus dem Eintrag der aktuellen Paketversion in `Buildnotes.json` (Grossschreibung des Dateinamens beachten). Titel und Änderungen werden als Markdownüberschrift und Liste ausgegeben. Bei Tag-Releases muss der Tag zur Paketversion passen. Fehlende oder ungültige Einträge stoppen den Job vor dem Build; `release-notes.txt` und manuelle Texteingaben sind keine Ersatzquelle. Die Anzeige der bisherigen App-Neuigkeiten aus `release-notes.txt` bleibt unabhängig davon unverändert.

Build und Veröffentlichung sind getrennt: `PUBLISH_MODE=never` verhindert parallele Release-Erstellung durch Electron Builder. `scripts/publish-release.js` prüft Installer, Blockmap und `latest.yml`, verifiziert den GitHub-Tag und erstellt einen fehlenden Tag ausdrücklich am Workflow-Commit. Bestehende Tags werden nie verschoben. Ein neues Release bleibt während des Uploads ein Entwurf und wird erst nach vollständigem Upload mit `gh release edit --notes-file` veröffentlicht. Wiederholungen verwenden vorhandene Releases und ersetzen nur gleichnamige Dateien; frühere Builds bleiben erhalten. Fehler ausser HTTP 404 werden nicht als fehlendes Release/Tag behandelt. Die Workflow-Concurrency verhindert konkurrierende Veröffentlichungen. `test/releasePublication.test.js` prüft diese Abläufe mit isolierten Dateien und ersetzten GitHub-Aufrufen ohne externe Schreibaktionen.


## Schülerakten, Notenvorschlag und Crashdiagnose (16. November 2026)

`src/studentDossiers.js` liest einen separaten Excel-Snapshot mit SHA-256, ohne die aktive Klasse im globalen Reader umzuschalten. Es kombiniert Repetitionsnoten und -daten, die tatsächliche Joker-Datumsliste, Hausaufgaben samt historischem Gewicht, ausstehende lokale Exceleinträge, eindeutig dieser Datei/Klasse zugehörige Unterrichtssessions und lokal gespeicherte mündliche Beurteilungen. Nicht zuordenbare Altsessions ohne Dateipfad werden gezählt und sichtbar ausgeschlossen. Leere oder alte Angaben werden nicht als Nullnote oder nachträglich berechnete Lehrernote ausgegeben. Namen erlauben die Zuordnung nach einer Zeilenumordnung; bei gleichnamigen Schülern wird zusätzlich die Quellzeile verlangt. Wenn Anzahl gleichnamiger Personen in aktuellem und historischem Klassenbestand abweicht, bleiben solche historischen Zuordnungen unberücksichtigt.

`src/studentDossierView.js` erzeugt die ausschliesslich lesbare HTML-Ansicht und eine separate helle A4-Druckvorlage mit escapten Inhalten. `public/studentDossiers.js` führt Klasse → Schüler → Akte, bewahrt die laufende Session, nutzt die gemeinsame Seitenbewegung und den bestehenden Editor-Entwurfsschutz. `src/studentDossierIpc.js` stellt `dossiers:get` und `dossiers:export` bereit. Exporte sind an Dateipfad, Snapshot-Fingerabdruck und bei Einzelakten Schülername/-zeile gebunden. Ein Dateiwechsel, umgeordnete oder geänderte Exceldatei stoppt den Export mit einem Hinweis auf erneutes Öffnen. Dateidialoge bestimmen das Ziel; der Hauptprozess druckt sequenziell über ein verborgenes, isoliertes Electron-Fenster. Klassenexporte schreiben direkt in den Zielordner; Gesamtexporte erstellen dort Klassenordner. Vorhandene PDFs werden durch einen Dateinamenssuffix erhalten. Teilfehler nennen die Zahl bereits geschriebener Dokumente.

`src/assessment/grade.js` berechnet den bestätigten Vorschlag aus allen Kriterien: negative Kriterien invertieren (`6 - Wert`), gleich gewichteten Mittelwert bilden, `1 + (Mittelwert - 1) × 5 / 4`, auf eine Dezimalstelle runden. Ohne vollständige 1–5-Werte entsteht kein Vorschlag. `assessmentStore` validiert und speichert `teacherGrade`, `suggestedGrade` und `teacherGradeManual` zusammen mit den Kriterien. Alte Bewertungen werden nicht umgeschrieben. `presentRound` liefert dateigebundene Mitarbeitdaten. Rendererentwürfe enthalten manuelle Note und Bearbeitungsstatus; Noten erscheinen auch in Ergebnis-Mails. Für die lokale Lese-API entspricht `voluntaryCount` der Gesamtzahl der Vorführungen und `voluntaryUnknown` hat den Wert `0`. Akte und PDF zeigen nur den gemeinsamen Zähler.

`src/crashHandler.js` wird vor dem Hauptprozess installiert. Eine Einzelinstanzsperre verhindert konkurrierende Startmarker desselben Profils. `src/crashJournal.js` schreibt synchrone, begrenzte Diagnoseprotokolle und atomare Lauf-/Vorfallsmarker in `<userData>/crashlogs/`. Unbehandelte Main-Ausnahmen werden protokolliert und beenden den Prozess; Promise-Fehler, Rendererfehler, Prozessverlust, Ladefehler und Renderer-Hänger werden erfasst. `public/crashReporter.js` meldet globale Fehler und Promise-Rejections früh im Renderer. Main-/Renderer-Konsole schreibt Fehler ins technische Protokoll; normale Schüler-/Sessiondaten werden nicht als Diagnosekontext angehängt. Bekannte Zugangsdaten, Autorisierungswerte, E-Mail-Adressen, URL-Parameter und Windows-Benutzerverzeichnisse werden bereinigt. Native Crashdumps werden lokal von Electron erstellt; es gibt keinen automatischen Electron-Upload und keine Dump-Mail.

`src/crashWatchdog.js` läuft als eigener verborgener Node-Prozess über Electron. Ein Heartbeat alle drei Sekunden erlaubt nach 45 Sekunden Hauptprozessstillstand einen dauerhaften Hängerbericht auch bei blockierter Main-Ereignisschleife. Der Watchdog beendet die App nicht gewaltsam und startet sie nicht automatisch neu. Ein schlafender Computer wird beim Aufwachen anhand des Zeitabstands der Watchdogprüfungen erkannt. Renderer-Hänger über zehn Sekunden bzw. Prozessabstürze bieten Warten oder Neuladen im nativen Dialog. Bei komplett blockiertem Hauptprozess ist ein manuelles Beenden/Neustarten erforderlich; das unabhängige Protokoll bleibt erhalten. Ordentliches `will-quit` markiert den Lauf sauber; direktes Prozessende oder Stromausfall wird beim nächsten Start als unerwartetes Ende erkannt.

Nach `crash:ready` fragt der Renderer `crash:startup` einmal ab. Nicht gesendete ältere Berichte werden bei eingerichteter Brevo-Verbindung mit dem bestehenden SMTP-Adapter ausschliesslich an support@akzuwo.ch gesendet. Erst bestätigter SMTP-Erfolg setzt den Versandstatus; bei Fehlern bleibt der Bericht für den nächsten Start bestehen. Die Startmeldung nennt lokalen Speicher-/Versandstatus. `crash:open-logs` öffnet den Diagnoseordner. Tests verwenden ausschliesslich temporäre Profile und ersetzten Mailtransport.

Prüfungen: `node --test --test-concurrency=1 test/studentDossiers.test.js test/crashHandler.test.js`, `node scripts/student-dossiers-ui-check.cjs`, die erweiterten `test:assessment`-/`test:homework`-Abläufe sowie `npm test`. Die Akten-Desktopprüfung verwendet native Maus-/Tastatureingaben, alle drei PDF-Umfänge, Abbruch, Editorentwürfe, unveränderte Excel-/Sessiondateien, ersetzten Supportversand und echten Rendererprozessabsturz mit Neuladen. PDF-Prüfartefakte liegen nur lokal unter `.ui-polish-smoke/`.


### Verfeinerte Aktennavigation und Exportauswahl (16. November 2026)

`#dossiers-view` trennt den festen `.dossiers-header` mit Zurück, Titel und Exportbutton von `#dossiers-body`. Der Exportumfang wird im zugänglichen `#dossiers-export-modal` gewählt; verfügbare Optionen folgen der aktuellen Klasse/Person. Die vorhandenen Export-IPC-Aufrufe, Snapshotprüfungen und Dateidialoge bleiben erhalten. Dialogschliessen, Escape, Hintergrundklick und Fokusübergabe verwenden `uiMotion`. Die Auswahlseiten zeigen keine historischen Sessionhinweise mehr.

`.page-back-link` ist vom Kristall-Controlmaterial ausgenommen: Textkante gleich Titelkante, kleiner links ausgerückter SVG-Pfeil, kein Pillrahmen. `src/studentDossierView.js` ergänzt nur für die Appansicht einen SVG-Aufklapppfeil und einen Inhaltwrapper; die PDF-Vorlage bleibt unverändert. `uiMotion.bindDisclosure` behält native Details-/Summary-Semantik und animiert Inhaltshöhe/Deckkraft mit GSAP. Ein zweiter Klick kehrt von der aktuellen Höhe um; Reduced Motion beendet laufende Übergänge unmittelbar. Die Desktopprüfung kontrolliert Abstände, Exportposition vor/nach Scrollen, die drei Modalebenen, Fokus/Escape/Tab sowie Maus-/Tastatur-Aufklappen und schnelle Umkehr.


## Gemeinsame Fragen und sicherer Sessionabschluss (17. November 2026)

`public/questions.js` exportiert `askQuestion({title, content, buttons: [button1, button2], highlight: 1|2|null, focus: 1|2, destructive: 1|2|null})`. Standard: Hervorhebung und Fokus auf Button 1. Das Promise liefert `{action: 'button1'|'button2'|'cancel', reason: 'button'|'escape'|'backdrop'}`. Titel/Inhalt/Buttons sind Plaintext (Grenzen 160/8000/90 Zeichen). Eine Warteschlange hält Fragen nacheinander; Fokusführung und das Wiederherstellen bisheriger `inert`-Zustände sind zentral. Das dynamische `#question-modal` verwendet die bestehende `uiMotion`-Animation und den vorhandenen Glasrenderer. Dessen allgemeine Heuristik für Hintergrundklicks überspringt diesen Dialog, damit keine Buttonbeschriftung als Bestätigung interpretiert wird. Optik in `public/kristall/kristall.css`, keine zweite Materialimplementation.

`public/sessionFinishFlow.js` koordiniert Entscheidungen und die optionale Fortsetzung nach der Noteneingabe. `session:finish-status` liest Session, tatsächlich gespeicherte Repetitionsnoten, aktuellen Auswahl-Token und laufende Speicherung im Hauptprozess. `src/sessionFinish.js` validiert beim `session:finish`-Aufruf Session-ID und Auswahl-Token erneut. Eine leere Session oder offene Repetition erfordert die jeweilige explizite Freigabe; während einer Speicherung wird das Ende abgelehnt. Die gemeinsame Sperre umfasst manuelle Noten, Joker, KI-Noten und Hausaufgabenschreibvorgänge; sie wird auch vor einem App-Ende ohne aktive Session geprüft. Auch der alte `end-teaching-session`-Kanal führt durch diese Prüfung.

Das `ok`-IPC verhindert parallele Notenspeicherungen und sendet `finished` mit Fehler, wenn keine Speicherung bestätigt werden konnte. Nur nach Excelerfolg beziehungsweise dauerhaftem Backup mit bestehender Excel-Warteschlange wird die Repetition protokolliert, der Auswahl-Token abgeschlossen und `repetition-saved` mit ursprünglicher Session-ID und Auswahl-Token gesendet. Die bereits vorhandene Warnung über ausstehende Exceländerungen bleibt erhalten. Die Fortsetzung akzeptiert ausschliesslich eine passende Notenbestätigung; Joker, neue Auswahl, Abbruch, Fehler oder ein Sessionwechsel setzen keinen alten Beendigungswunsch fort.

Einfache Bestätigungen in `assessmentRenderer.js` und `aiRenderer.js` verwenden dieselbe Fragenfunktion; Formulare und Migrationsvorschauen bleiben eigenständig. Die zwei neuen öffentlichen Module sind explizit in `build.files` enthalten. Es wurde kein Installer erstellt.

Prüfungen: `npm run test:session-close` umfasst Guard-, Zustands- und Ablauf-Unit-Tests sowie echte Appstarts mit separaten Profilen für Notenspeicherung vor dem Schliessen, explizit übergangene Leerwarnung und direktes Schliessen ohne Session. Native Maus-/Tastatureingaben prüfen zwei Desktopgrössen, Abbrechen, Fokus und erhaltene Eingaben nach einem simulierten Speicherfehler sowie den nativen Schliessschutz bei verzögerten Joker-/Hausaufgaben-Callbacks. Screenshots liegen unter `.ui-polish-smoke/balanced-*.png`. Weitere betroffene Prüfungen sind `npm test`, `test:ui`, `test:homework`, `test:assessment`, `test:integrations`, `test:debug`, `test:kristall` und `test:notifications`.


## Einstellungen: Scrollsynchronisation und Touch (17. November 2026)

`scrollEffects.js` schreibt die positionsabhängige Verschiebung und Deckkraft zusammen und zeichnet anschliessend die optische Ebene unmittelbar im selben Animationframe. Der frühere nachgelagerte 90-ms-Springtakt entfällt; er liess den feststehenden Canvas hinter Text und CSS-Schalterspur zurückbleiben. Auch das Zurücksetzen bei Reduced Motion zeichnet sofort neu. Die vorhandenen DOM-Bounds und Clipgrenzen bleiben die gemeinsame Geometriequelle; CSS-Fallback und Leerlauf bleiben ohne zusätzlichen Animationsloop.

`#settings-class-picker` liegt in `#settings-class-fields` innerhalb von `.settings-scroll-area`. Die Panelumschaltung in `settingsScope.js` steuert seine Sichtbarkeit gemeinsam mit den Klassenregeln. Die bestehende Entwurfssperre, Klassenzuordnung und Menüschliessung beim Scrollen bleiben erhalten. `kristall.css` setzt das vererbte `-webkit-tap-highlight-color` auf transparent; Pointerereignisse, LiquidSurface-Rückmeldung und Tastaturfokus werden weiter nativ verarbeitet.

`npm run test:settings` prüft den tatsächlichen Shaderaufruf gegen die DOM-Geometrie im selben Frame in beiden Panels, Scrollen in beide Richtungen, native Wheel- und Touch-Eingaben am Desktop, die mitwandernde Auswahl, festes Chrome, Menüschliessung, einfache Aktivierung, Schalter/Slider und Reduced Motion. Die bestehende Sliderprüfung deckt Werte, Grenzen, Tastatur, Mausziehen und Speichern/Laden ab. Weitere betroffene Prüfungen: `npm test`, `test:homework`, `test:ui` und `test:kristall`. Alle Profile und Daten sind isolierte Fixtures.

Der gemeinsame Fragedialog verwendet 390 px Breite, 26 px Padding, 10 px Titelabstand und 34 px Abstand vor den matten Aktionen. Ein Raster mit zwei gleichen Spalten, 12 px Abstand und `align-items: stretch` hält beide Buttons auch bei umbrochenem Text gleich hoch. `sessionFinishFlow.js` markiert die zweite Aktion beim Sessionende und beim Schliessen der App als destruktiv. `test:session-close` überprüft Buttonmasse, Farben und Hover-Leuchten mit nativen Mausereignissen. `--question-spacing` misst diese Geometrie bei beiden Desktopgrössen und prüft die CSS-Fallbackdarstellung.


## Schülerakten: aktuelle Kontaktadresse und PDF-Versand (17. November 2026)

`assessment/studentContact.js` führt eine private, ergänzende `student.emailHistory` in den vorhandenen Beurteilungsdaten. Bestehende Schüleradressen und historische Rundeneinträge werden beim Lesen ohne Dateischreibzugriff übernommen. Bekannte Antwortkennungen werden nicht erneut als Änderung angewendet; die Abgabezeit bestimmt die neueste Schüleradresse über alle Runden hinweg. Manuelle Änderungen bleiben bis zu einer neuen aktuellen Schülerabgabe bestehen. Alte Rundensynchronisation und Auswahl einer älteren Antwort setzen keine neuere Adresse zurück. Historische Rundendaten und Adressen bleiben gespeichert. `publicStudent` und `publicRound` entfernen private Historien, rohe Antwortsammlungen und historische Adressfelder vor der Rendererübergabe; Akten enthalten ausschliesslich `email` als aktuellen Kontakt.

`getSharedAssessmentStore` stellt den schreibenden IPC-Modulen dieselbe Instanz pro Profildatei bereit. Damit überschreibt eine spätere Autosynchronisation keine manuelle Adressänderung aus einem veralteten Speicherstand. `public/studentDossiers.js` öffnet das native E-Mail-Formular in `#dossier-email-modal` über `uiMotion`. Der Dialog übernimmt die gewählte Person und ihre aktuelle Adresse beim Öffnen. Die Akte holt während der Bearbeitung eintreffende Hintergrundaktualisierungen nach dem Schliessen nach. `test:dossiers` prüft Fokus, Abbruch, Eingabevalidierung und Speicherung. `dossiers:set-email` prüft Dateifingerprint, Klasse, Zeilenkennung, Namen und erwartete bisherige Adresse. Ein fehlgeschlagener Speichervorgang setzt auch den Arbeitsspeicher zurück. Gleichnamige Personen erhalten getrennte Schülerkennungen.

`studentDossierPdf.js` erzeugt dieselbe isolierte Electron-A4-PDF für Export und Versand. `studentDossierMail.js` trennt `dossiers:prepare-mail` (nur Vorschau) von `dossiers:send-mail` (explizit bestätigter Versand). Zufällige Einmaltoken laufen nach zehn Minuten ab. Die ausgewählten Akten und Empfänger werden per SHA-256 an die Vorschau gebunden und vor sowie nach jeder PDF-Erzeugung erneut mit Datei und Daten verglichen. Export und Versand teilen eine Sperre. Fehlende Adressen blockieren die gesamte Auswahl. Jede Nachricht enthält genau einen Empfänger und dessen eigene PDF; kein CC/BCC. Der Versand nutzt den vorhandenen zentralen Brevo-Mailadapter (`mainAssessment.requireMailer`). Transport und PDF-Erzeugung sind für Tests ersetzbar. Teilergebnisse nennen Erfolg und Fehler; ein gesonderter Wiederholungstoken beschränkt erneute Vorschauen auf nicht erfolgreich versendete Personen. Es gibt keinen automatischen Neuversand.

Prüfungen: `test/studentDossiers.test.js` deckt Chronologie, manuelle Änderungen, Datenerhalt, Migration, Namensgleichheit, Konflikte und Speicherfehler ab. `test/studentDossierMail.test.js` prüft Einzel-/Klassen-/Gesamtversand, private Anhänge, Einmaltoken, fehlende Konfiguration/Adressen, veränderte Daten während der PDF-Erzeugung, Teilfehler und Wiederholung. `npm run test:dossiers` ergänzt native Desktopbedienung, echte Electron-PDFs und ersetzten Mailtransport in einem temporären Profil; Arbeitsmappen, Sessiondaten und Originale bleiben erhalten. Die PDF-Anhänge werden zusätzlich auf die jeweilige Person und gerenderte Darstellung geprüft. Keine echten Testmails, kein Installer und keine Veröffentlichung.




## Einstellungen und Bestätigungen: UI-Überarbeitung (2. Dezember 2026)

`settingsScope.js` steuert sechs Kategorien über vorhandene DOM-Felder. Die Felder und ihre IPC-/Persistenzverträge bleiben erhalten. `settings-navdock` steht im zweispaltigen `settings-layout`, einschliesslich der bestehenden nativen Klassenauswahl mit Custom-Select-Darstellung. Nur `.settings-scroll-area` scrollt. Klassenauswahl, laufende Live-Speicheranfragen, bestätigte Werte und Rollback bleiben unabhängig von der Kategorie. Ohne Klasse wird das deaktivierte Fieldset verborgen. Der vorhandene `LiquidMarker` aus `kristall/motion.js` übernimmt die vertikale Navigation; es gibt keinen zweiten Materialrenderer. `scrollEffects.js` beobachtet die tatsächlichen Felder innerhalb der Kategorien.

Gemeinsame CSS-Varianten `action-button` mit `action-primary`, `action-secondary`, `action-danger` und `action-inline` sind explizit von der Kristallregistrierung ausgeschlossen. Einstellungen deklarieren sie statisch, `questions.js` wählt sie aus `highlight`/`destructive`; destruktiv hat Vorrang. Die Fragekarte bleibt als Glasfläche registriert. Andere Dialoggrössen und Geschäftslogik sind unverändert.

Prüfung: `node scripts/liquid-refinement-focused.cjs --settings-redesign` erfasst sechs Kategorien, drei Desktopfenstergrössen und beide vorhandenen Themes, fixe Navigation, leeren Klassenzustand, native Live-Eingaben und vier zentrale Bestätigungen. `--question-spacing` prüft kompakte Geometrie, semantische matte Aktionen, native Aktivierung und echten WebGL-Kontextverlust. `--settings-scroll-touch` und `--settings-sliders` behalten die Prüfungen von Canvas-/DOM-Synchronität und nativer Slider-/Togglebedienung. Screenshots liegen lokal in `.ui-polish-smoke/`.
