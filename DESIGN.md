# Repetierer – Kristall / Liquid Glass

Stand: 17. November 2026. Verbindliche Beschreibung der aktuellen App. Technische Umsetzung: [Architekture.md](Architekture.md), Arbeitsregeln: [AGENTS.md](AGENTS.md).

## Gestaltungsziel und Plattform

Eine ruhige Desktopoberfläche für Lehrpersonen. Eine dunkelgrüne, abstrakte Landschaft bildet die gemeinsame optische Szene. Durchsichtige Kristallflächen brechen diese Szene an weichen gerundeten Kanten. Klare Typografie, nachvollziehbare Zustände und wenige bewusst gesetzte Glasflächen tragen die Bedienung.

Die Windows-Electron-App hat ein festes Fenster von 1100 × 800 Pixeln. Desktopprüfungen dürfen zusätzlich 1440 × 900 verwenden. Kein mobiles App-Layout entwerfen oder prüfen. Die gesonderte Schülerumfrage ist responsiv; die Benachrichtigungskomponente besitzt ebenfalls schmale CSS-Abstände, ohne daraus einen mobilen Appmodus zu machen.

Keine Fotos, kein Mauszeigerleuchten, kein Titelglitzern. Es gibt ein sichtbares Design; keine Designauswahl in den Einstellungen. Historische Theme-Werte werden intern kompatibel gelesen.

## Material, Farbe und Schrift

Die Szene liegt in `public/kristall/assets/scene.svg`. Das gemeinsame WebGL-Material verwendet Brechung 1, Frost 0, Tönung 0.08, Helligkeit 1, Kontrast 0 und Fokus 0. Der Hintergrund bewegt sich nicht mit dem Mauszeiger. Transparente lokale Zeichenflächen für Dropdowns und Benachrichtigungen verwenden denselben Shader und dieselbe Szenenabbildung. Bei WebGL-Ausfall bleibt eine lesbare CSS-Glasdarstellung erhalten.

Die App verwendet die vorhandenen lokalen Schriftdateien und weisse Schrift mit abgestuften Deckkräften. Überschriften haben klare Grösse und Gewicht; Hilfstext bleibt zurückhaltend. Lichtkanten sind dünn und gerundet, Flächenschatten weich. Transparenz darf die Lesbarkeit nicht aufheben. Weiss ist die allgemeine Hoverfarbe; destruktive Aktionen verwenden Rot. Fokus bleibt erkennbar, ohne zusätzliche leuchtende Eingabeboxen.

Das Hauptfenster hat ausgeprägt runde, gläserne Aussenkanten mit 32 px Radius. Der abgetrennte Header besitzt unten eine gerade Kante. Die gerundete Fenstermaske bleibt davon unabhängig. Glas zeigt sich durch Brechung, Kantenlicht und Bewegung; zusätzliche kleine Boxen um jedes Icon sind nicht erwünscht.

## Fenster, Drawer und Navigation

Der Header bleibt bei Seitenwechseln stationär. Links stehen Menü und grösserer Appname, rechts Drei-Sterne-KI-Icon, Zahnrad und Fensteraktionen. Das Zahnrad dreht beim Hovern um seine eigene Mitte. Werkzeugicons besitzen keine Glasbubble; Hover zeigt Farbwechsel und weissen Glow. Schliessen der App wird beim Hovern rot mit rotem Glow.

Der Drawer ist am Fenster angebunden. Öffnen blendet den Hauptinhalt nicht aus. Titel gross, linksbündig auf der Iconachse; Hilfe daneben auf derselben Höhe und ausreichend gross. Kategorien sind keine Pills. Hover glüht nur leicht weiss. Dateiverwaltung ist ein Untermenü mit eigener weicher Übergangsbewegung; Zurück steht über dem Titel.

Während einer Session schweben Mitarbeit, bei aktivierter Klassenoption Hausaufgaben und Repetition gemeinsam im kompakten Dock kurz über dem unteren Fensterrand. Alle Ziele sind ausreichend breit, der Abstand klein. Kein Auswahlunterstrich. Session beenden ist eine Pill rechts oben, ausserhalb der Repetitionskarte, mit rotem Hover. Dock und Beenden werden wie der Header nicht von der Seitenanimation bewegt.

## Seiten und Eingaben

Der Navdrawer enthält „Dokumentationen“ als Untermenü mit derselben Bewegung und Zurück-Navigation wie Dateiverwaltung. „API Dokumentation“ öffnet den nativen Speichern-Dialog für eine offline mitgelieferte Markdown-Referenz. Der Button ist während des Exports gesperrt; Erfolg und Fehler verwenden die gemeinsamen Benachrichtigungen, Abbrechen bleibt still. „Bedienungsanleitung“ ist bis zur Erstellung sichtbar deaktiviert und mit einem kurzen Verfügbarkeitshinweis erklärt. Es wird keine leere Anleitung exportiert.

Klassenauswahl steht offen auf der Inhaltsfläche. Klassen erscheinen als etwa drei Glas-Pills pro Zeile; keine Klasse erhält einen dauerhaften Auswahlzustand. Dateiinfo steht nahe dem unteren Rand. Keine Drei-Schritte-Anzeige, kein Datei-wechseln-Button und keine zusätzliche äussere Karte.

Bei den Abwesenheiten folgen die Zähler direkt auf Titel und Klasse. Die dreispaltige Namensliste nutzt den verfügbaren Platz bis zu den Aktionen. Schüler-Pills sind echte Buttons mit `aria-pressed`. Abwesende Personen erhalten eine leichte rötliche Tönung. Scrollen und Rücknahme der Auswahl bleiben möglich. Mitarbeit zeigt ebenfalls etwa drei Schüler-Pills pro Zeile, ohne äussere eigene Box. Einträge bleiben in der Session nachvollziehbar. Beim Schliessen der App mit laufender Session bietet der gemeinsame Fragedialog „Zurück zur App“ oder „Beenden und schliessen“. Die zweite Aktion beendet nach den nötigen Prüfungen die Session und schliesst anschliessend die App. Ohne laufende Session schliesst die App direkt.

Repetition hat einen grossen Titel nahe dem oberen Kartenrand. Start, Freiwillig, Chancen, Undo, Redo und Hilfe bilden eine gleich hohe Werkzeugzeile. Im Roulette stehen nur Vornamen, ohne die Personenidentität zu ändern. Notenleiste und Aktionen poppen nach dem Start hinein; während des Roulettes ist die Eingabe gesperrt. Note ist deutlich lesbar. Der Noteninput hat nur eine Unterlinie, auch beim Fokus keine leuchtende Pill. Joker und Note haben genügend Abstand zum rechten Rand. Ein bestätigter Speichervorgang nutzt die gemeinsame Erfolgsbenachrichtigung; es gibt keine zusätzliche Checkmark-/Tropfen-/Receipt-Anzeige.

Das Vorführen von Hausaufgaben ist immer freiwillig. Die Auswahlseite zeigt anwesende Schüler als dieselben offenen Auswahl-Pills wie Mitarbeit. Nach der Auswahl folgt dieselbe Repetitionskarte mit Werkzeugzeile, grossem Namen und der identischen Notenleiste mit Unterlinie, Abbrechen und Speichern. Nach bestätigtem Speichern kehrt die Ansicht zur Schülerauswahl zurück. Zurück erlaubt eine andere Person. Standard: aktiviert, Gewicht 1.2 und ein zusätzlicher Joker nach jeweils zwei benoteten Vorführungen. Die Klassenregler ändern Gewicht und Schwelle; Deaktivieren blendet den Dockeintrag aus und bewahrt vorhandene Noten. Beim erstmaligen Verwenden zeigt ein Dialog ohne Aufzählungspunkte die gemeinsame Excel-Erweiterung aller Klassen der Datei mit einer Sicherung. Bereits erweiterte Klassen und vorhandene Einträge bleiben erhalten; ein Klassenwechsel erzeugt keinen weiteren Erweiterungsdialog. Nach dem Speichern gelten dieselben Seiten- und Meldungsbewegungen wie bei Repetition.

Im Mitarbeit-Dialog stehen fette Zahlen ohne Kreise. Auswahl reagiert direkt mit Gewicht, kleinem Impuls und dezentem Glow. Eine Aktivierung speichert genau einen Eintrag, auch bei Doppelklick. Der Auswerten-Button besitzt keine zusätzliche Hülle.

Die Schülerbuttons unter «Mitarbeit» zeigen die Anzahl der Einträge und die erfassten Punktwerte der laufenden Session. Die beiden Pfeile neben «Auswertung» nehmen die letzte Mitarbeit zurück oder stellen sie wieder her. Sie sind nur verfügbar, wenn die entsprechende Aktion eine Mitarbeit ist.

## Protokoll und Backup

«Protokoll → Backup anzeigen» zeigt die letzten 100 Einträge mit den neuesten zuerst. Noten, Joker, Hausaufgabennoten und mündliche Mitarbeit mit Punktzahl sind unterscheidbar. Ein Rechtsklick auf einen Eintrag öffnet «Zu diesem Stand zurückspringen». Bei Mitarbeit ist zusätzlich «Diese Punkte rückgängig machen» für die einzelne Bewertung verfügbar. Klick, Eingabe, Leertaste, Menütaste und Umschalt+F10 öffnen dasselbe Menü. Pfeiltasten wechseln die Aktion. Escape oder ein Klick ausserhalb schliesst das Menü.

Der gemeinsame Fragedialog nennt den gewählten Eintrag und die Auswirkungen auf Excel und Mitarbeit. Der Fokus liegt auf «Abbrechen». Der gewählte Eintrag bleibt beim Zurückspringen erhalten. Bei einer Excel-Änderung nennt die Erfolgsmeldung die zuvor erstellte Sicherungskopie. Einzelne Punkte lassen sich direkt in der geöffneten Liste zurücknehmen.

Einstellungen sind eine eigene Seite mit maximal 1100 px Gesamtbreite. Links steht ein freistehendes vertikales Kristalldock (210 px, Radius 28 px), rechts mit 40 px Abstand der allein scrollende Einstellungsbereich. Header, Dock und Klassenauswahl bleiben beim Scrollen fest. Das Dock gliedert sich durch eine dezente Linie in Global (Darstellung, Lokale KI, Integrationen, Cloud-Dienste) und Klasse (Repetition, Hausaufgaben). Der vorhandene LiquidMarker gleitet zwischen den Einträgen; Kategorienwechsel bewegen nicht die gesamte Seite. Pfeiltasten nach oben/unten sowie Home/End wechseln Kategorien. Die gewählte Klasse bleibt dabei erhalten. Beim Öffnen ist nur die Klasse einer aktiven Session vorausgewählt. Ohne Klasse erscheint ein ruhiger Hinweis; die deaktivierten Regeln sind ausgeblendet. Auswahl und sofortiges Speichern bleiben unabhängig von der aktiven Session. Alle Klassenregeln bleiben lokal im Profil; bestehende Daten bleiben beim Deaktivieren erhalten. Native Kristallslider und Schalter behalten ihre Gestaltung und Tastaturbedienung. Gruppen stehen offen mit dezenten Trennlinien ohne zusätzliche Cards.

Einstellungsaktionen und zentrale Bestätigungen teilen matte `action-button`-Varianten: Primary hell mit dunkler Schrift, Secondary dezent, Danger rot und Inline für kompakte Textaktionen. Die Buttons haben keine Kristallregistrierung oder Brechung. In den Einstellungen bleibt der Rotton gedämpft. Für Bestätigungen gilt die unten beschriebene Hervorhebung. Einstellungsaktionen bleiben Pills mit 42 px Mindesthöhe und inhaltsabhängiger Breite. Kopieren steht mit Copy-Icon unmittelbar am API-Zugriffspfad. Fokus ist klar erkennbar; Hover und Press reagieren sanft und respektieren Reduced Motion.

Excel bearbeiten ist eine eigene Seite, auch ausserhalb einer Session. Im Kopf stehen Titel, Datei/Klassenanzahl und rechts die Klassenauswahl. Eine klare Tabelle verwendet Zeilennummer, Name, Joker, bestehende Noten und Löschen. Bearbeitbare Werte haben ruhige Linien, keine eigene Glaslinse pro Zelle. Neue Person und Speichern stehen in klar getrennten Aktionsbereichen. Ein Klassen- oder Seitenwechsel mit Entwurf verlangt eine sichtbare Entscheidung; fehlgeschlagenes Speichern bewahrt den Entwurf.

Statistiken zeigen geordnete Kennzahlen mit Typografie statt verschachtelten Karten. Durchschnittliche Repetitionsdauer erscheint nur aus tatsächlich gemessenen Einträgen; fehlende Altwerte sind keine Nullmessungen. Auswahl, Detailwerte und Scrollbereich folgen derselben Designsprache.

«Mündliche Mitarbeit» beginnt mit derselben Klassenauswahl wie der Sessionstart. Die Klassen stehen im gleichen dreispaltigen Raster mit Dateiname und Klassenanzahl darunter. Ohne geladene Klassen stehen «Excel-Datei öffnen» und «Klassenliste importieren» bereit. Die Auswahl gilt nur für die Beurteilungen. «Zurück» über dem Titel der Rundenübersicht führt zur Klassenauswahl.

Das runde Plus unten rechts bleibt beim Scrollen der Rundenübersicht sichtbar. Es öffnet «Runde erstellen» mit der gewählten Klasse, dem Titel und der optionalen Abgabefrist. Der Fokus beginnt im Titel und kehrt nach dem Schliessen zum Plus zurück. Escape, ein Klick auf den Hintergrund oder «Abbrechen» verwerfen die Eingabe. Während des Speicherns bleibt der Dialog geöffnet. Ohne Datum zeigen Dialog und Rundenliste die Standardfrist der Online-Umfrage von 30 Tagen.

«Einladungslink kopieren» übernimmt nur die URL in die Zwischenablage. Die Klassenübersicht öffnet einen Schüler direkt. Noch nicht gespeicherte Lehrerbewertungen und Kommentare bleiben bei der Navigation als Entwurf erhalten.

In der Lehrerbeurteilung steht der Name im festen Kopf, daneben klein die Position in der Klasse. Rechts zeigt ein schmaler Balken mit Zähler den Fortschritt für diese Person. «Mitarbeit aus den Sessions» fasst Beiträge, Durchschnitt und Beteiligung in einer Zeile zusammen. Die sechs Kennzahlen lassen sich aufklappen. Durchgehende Abwesenheit und fehlende Sessiondaten sind unterscheidbar.

Das Raster stellt pro Kriterium Selbstbeurteilung, eigene Bewertung und Differenz nebeneinander. Die Zahlen 1–5 liegen direkt auf dem nativen Regler. Erst eine bewusste Eingabe zeigt die Markierung und den Wert mit Skalentext. Die Sprechblase öffnet einen optionalen Kommentar unter der Zeile und ist bei vorhandenem Text gefüllt. Es folgen vorhandene Schülerbemerkungen, Gesamtkommentar, Note mit aufklappbarer Berechnung und die Speicheraktionen. «Speichern & weiter» ist die Hauptaktion und führt bei der letzten Person zur Übersicht.

Die Abgabefrist zeigt die zulässige Spanne (heute bis höchstens 90 Tage) direkt am Datumsfeld. Ungültige Fristen werden vor dem Anlegen einer Runde erklärt. Geschlossene Runden bieten eine neue Abgabefrist und «Runde wieder öffnen»; Umfragelink und Antworten bleiben erhalten. Noch nicht veröffentlichte Runden können ihre Frist korrigieren und denselben Entwurf erneut veröffentlichen. Die App synchronisiert veröffentlichte Runden der geladenen Exceldatei alle 30 Sekunden, auch ausserhalb der Umfrageansicht. Hintergrundaktualisierungen dürfen ungespeicherte Lehrerbewertungen, Eingaben und Tastaturfokus nicht ersetzen.

## Dropdowns

Im globalen Integrationsbereich steht der native Schalter „Lokale Lese-API“ mit Adresse und kopierbarem Schlüsseldateipfad. Die Cloudverbindung wird beim Appstart und danach alle fünf Minuten automatisch authentifiziert geprüft. Manuelle Verbindungstest-Buttons entfallen; der letzte Prüfstatus bleibt sichtbar. Die Mailanzeige nennt Cloudversand mit gemeinsamer Restquote oder lokales SMTP. Bei verfügbarem Cloudversand sind sämtliche SMTP-Aktionen und der lokale Limit-Regler ausgeblendet. Das feste Cloudlimit ist nicht editierbar. „Konfiguration entfernen“ steht mit inhaltsabhängiger Breite am Ende der Kategorie Cloud-Dienste. Fehler verwenden weiterhin die gemeinsamen Benachrichtigungen, dauerhafte Verbindungszustände bleiben bei der Integration.

Native Selects bleiben Daten- und Formquelle, ein gemeinsamer Combobox-/Listbox-Controller liefert die Darstellung. Die geöffnete Liste ist rechtsbündig zum tatsächlich angeklickten Button, mit ausreichend Platz für den Pfeil. Beschriftungen oder leere Bereiche auf gleicher Höhe öffnen sie nicht.

Die Liste ist eine gerundete, klare Kristalllinse mit echter Szenenbrechung und weichem Auf-/Zupoppen. Das aktuell ausgewählte Element erhält weder einen andersfarbigen Hintergrund noch einen Tick. Tastaturfokus bleibt unterscheidbar. Escape, Pfeiltasten, Home/End, Eingabe und Suche per Tippen funktionieren. Behinderte Auswahlfelder lassen sich nicht öffnen.

## KI-Assistent

Neben «Lokale KI» in den Einstellungen steht ein freies Fragezeichen mit Tooltip: ohne Pill, Glasfläche oder Rahmen, mit leichtem weissem Glow beim Hover und erkennbarem Tastaturfokus. Sie öffnet jederzeit dieselbe Erklärung zu Einrichtung, lokaler Verarbeitung, Fähigkeiten und bestätigten Änderungen. Vor dem Einrichten öffnet sich diese Erklärung mit einer ausdrücklichen Downloadfreigabe. «KI-Integration entfernen» verlangt eine Bestätigung und deaktiviert den Zugriff in Repetierer dauerhaft bis zur erneuten Einrichtung; Ollama, Modelle und Fachdaten bleiben erhalten. Entfernen und Einrichten sind unmittelbare Integrationsaktionen, unabhängig vom Speichern anderer Einstellungen.

Im Header steht nur das Drei-Sterne-Icon. Der Begrüssungs-Orb bleibt im leeren Chat. Keine Chatvorschläge, kein grüner Bereit-Punkt, kein Hinweistext unter dem Composer und keine leuchtende Eingabeumrandung. Senden ist ein korrekt ausgerichteter Pfeil nach oben.

Die Nutzernachricht wird vor dem Flug in ihrer endgültigen Pillgrösse gemessen. Sie fadet während des beschleunigten Fluges ein. Am Ziel darf sie erst nach der Landung sichtbar sein. Nach dem Absenden scrollt der Verlauf ganz nach unten. Erst nach der Landung erscheinen drei Tipp-Punkte, falls die KI noch arbeitet.

KI-Antworten haben keine Pill und werden schrittweise als Text eingeblendet. Die Ausgabeanimation stellt bereits empfangenen Text dar. Änderungsbestätigungen bleiben konkrete Karten mit Aktionen; Fehler verwenden das gemeinsame Meldungssystem und bei Bedarf eine neutrale Erneut-versuchen-Aktion im Verlauf.

## Einheitliche Benachrichtigungen

Eine Meldung erscheint oben mittig unterhalb des Desktopheaders. Ein kurzer weicher Plopp bewegt sie von oben herein, streckt sie leicht und lässt sie sanft zur Ruhe kommen. Die gerundeten Kanten brechen dieselbe Szene wie die übrige App. Die Fläche ist gleichmässig getönt, ohne Farbverlauf pro Meldungstyp:

| Typ | Tönung | Inhalt |
| --- | --- | --- |
| Fehler | Rot | Fehlersymbol, kurzer Titel, konkreter Fehler und nächster sinnvoller Schritt |
| Warnung | Orange | Warnsymbol, Einschränkung oder noch ausstehende Aktion |
| Information | Grau | Infosymbol, sachlicher Hinweis |
| Erfolg | Grün | Häkchen, bestätigtes Ergebnis |

Das Meldungsicon sitzt unabhängig von der Anzahl Textzeilen vertikal in der Mitte der gesamten Meldungsbox.

Standarddauer 6 Sekunden, in den Einstellungen in ganzen Sekunden von 2 bis 8 veränderbar. Danach bewegt sich die Meldung sanft nach oben hinaus. Kein Schliessen-Button und keine zusätzlichen Aktionen. Meldungen fangen keine Klicks ab und nehmen keinen Fokus. Fehler/Warnung verwenden `role=alert`, Information/Erfolg `role=status`. Texte bleiben Plaintext.

Mehrere Meldungen stehen mit gleichmässigem Abstand untereinander. Höchstens drei sind sichtbar; neue Meldungen entfernen bei Überfüllung die ältesten. Ein gleicher fachlicher Schlüssel aktualisiert dieselbe Karte und startet den Timer neu, etwa für Downloadfortschritt. Eine gemeinsame transparente Zeichenfläche bedient den gesamten Stapel. Auf schmalen Bildschirmen reduziert nur die Komponente Breite, Rand und Zwischenraum.

Alle bisherigen transienten Meldungen laufen über `notify.error`, `notify.warning`, `notify.info` oder `notify.success`. Notwendige Entscheidungen wie Updatefreigabe, Migration und Löschbestätigung bleiben Dialoge; dauerhafte Ladeanzeigen, Feldhinweise und Statusdaten verschwinden nicht nach einem Meldungstimer. Eine ausstehende Exceländerung ist eine Warnung und keine erfolgreich geschriebene Note.

## Bewegung, Dialoge und Scrollen

Seitenwechsel bewegen nur `#content`: die alte Seite zieht sich leicht zusammen und sinkt hinaus; die neue kommt von oben verkleinert hinein und federt weich auf ihre Endposition. Header, Hintergrund und Session-Chrome bleiben fest. Schnelle Navigation ersetzt die laufende Bewegung sauber.

Dialoge poppen mit leichter weicher Dehnung auf und schliessen über einen kurzen Impuls und ein sauberes Zusammenziehen. Keine X-Buttons und keine zusätzliche Hilfe-Fusszeile mit Trennstrich. Klick neben den Dialog schliesst ihn, Escape bleibt bedienbar; notwendige laufende Schreib-/Migrationsaktionen können das Schliessen vorübergehend sperren. Fachliche Bestätigungsaktionen bleiben im Dialog.

Scrollbereiche zeigen keine sichtbare Scrollbar, behalten aber native Maus-, Touchpad- und Tastaturbedienung. Elemente fliegen positionsabhängig von unten hinein und oben hinaus; beim Hochscrollen umgekehrt. Die Bewegung wiederholt sich bei jedem Eintritt. Reduced Motion überspringt räumliche Bewegung und beendet bereits laufende Übergänge. Im Leerlauf gibt es keine permanente Animationsschleife.

## Appicon, Debug und Prüfung

Im Drawer stehen auch in der finalen App getrennt „Version 7.0.0“ und „Build 28.09112026“. Das Datum wird beim Bauen festgeschrieben. Hamburger und X verwenden dieselbe GSAP-Animation in beide Richtungen; das Kreuz wird aus den tatsächlichen Balkenmitten berechnet, auch bei schnellem Richtungswechsel und Reduced Motion.

Appicon ist das blaue R mit weissem Pfeil aus der gelieferten PNG. Die PNG bleibt mit 1254 × 1254 erhalten und besitzt transparente Ecken ausserhalb der blauen Rundung; das ICO enthält zehn 32-Bit-Grössen bis 256 × 256 mit echtem Alpha. Die vorherigen undurchsichtigen Originale liegen unter `design-reference/branding-before-transparency-2026-11-09/`. Alte Brandassets und ursprüngliche Designvorlagen liegen unverändert unter `design-reference/`.

Debug startet mit `--debug-mode` beziehungsweise `npm run start:debug` (ältere Flag-Aliase bleiben intern kompatibel). Bei der gepackten EXE darf `--debug` nicht direkt verwendet werden: Electron fängt es bereits vor dem App-Start als veraltete Node-Option ab. Das Debug-Menü gliedert sich in Meldungen (je ein Button für Nachricht, Warnung und Fehler), Updates und Testmail. Meldungen verändern weder Seite noch Daten. „Fake Update“ öffnet das Update-Modal als Vorschau. „Update mit Neustart“ simuliert Fortschritt und Installation und startet die App nach ausdrücklichem Klick wirklich neu; ein echter Download oder Installer wird nicht ausgeführt. Das Testmail-Formular sendet an genau eine eingegebene Adresse über die eingerichtete SMTP-Verbindung. Layout und Absender entsprechen der normalen Mitmachnoten-Mail, alle Inhalte sind erfundene Beispieldaten. Problem melden ist vorübergehend deaktiviert.

Passende Logik- und Desktop-UI-Prüfungen sind Pflicht. Materialänderungen zusätzlich gegen Kristall prüfen. Keine Installer automatisch erstellen; alte Builds niemals löschen. Prüfartefakte sind lokale Nachweise, keine neue Auslieferung.


## Schülerakten und mündliche Noten (16. November 2026)

Im Drawer heisst das bisherige Repetitionsziel „Session“ mit einem Fenster-/Play-Icon. Es führt in den zuletzt verwendeten Bereich der laufenden Session zurück. „Mündliche Mitarbeit“ ersetzt „Mitmachnote“. „Schülerakten“ öffnet zuerst die Klassen der geladenen Datei als Auswahl-Pills und danach alle Schüler, einschliesslich Abwesender und Personen mit sechs Repetitionsnoten. Die laufende Session bleibt erhalten. Ungespeicherte Excelentwürfe verlangen beim Wechsel dieselbe Behalten-/Verwerfen-Entscheidung wie im Editor.

Der feste Seitenkopf enthält links den Namen und rechts einen konstanten Optionenbutton; darunter scrollt ausschliesslich der Inhalt. „Zurück“ steht frei über dem Titel. Zwischen Auswahlhinweis und Klassen-/Schüler-Pills liegen 28 px Abstand. Die Klassen- und Schülerauswahl besitzen keine Fusszeilen mit Sessionanzahl oder Datenhinweisen. Offene Kennzahlen zeigen Repetition, Hausaufgaben, beide Notenschnitte, einfachen und gewichteten Gesamtschnitt, mündliche Note und Joker. Akte und PDF zählen alle Hausaufgabenvorführungen gemeinsam und zeigen pro Eintrag Note und Gewicht. Mitarbeit aus den Sessions zeigt Anwesenheit, Abwesenheit, erfasste Beiträge und deren Bewertung. Datierte Listen zeigen Noten, Joker und Beiträge. Mündliche Runden sind native, aufklappbare Details mit Selbst-/Lehrerwerten, allen gespeicherten Kommentaren und Note. Ein klarer Pfeil am rechten Rand dreht sich beim Öffnen; Inhaltshöhe und Deckkraft gleiten beim Auf- und Zuklappen weich. Schnelles Umkehren und Reduced Motion bleiben bedienbar. Die fachlichen Akteneinträge bleiben lesbar; die aktuelle E-Mail-Adresse ist über „Adresse bearbeiten“ änderbar. Fehlende historische Angaben bleiben als nicht erfasst sichtbar. Gleichnamige Personen werden nur mit passender Zeilenkennung zugeordnet; uneindeutige historische Zuordnungen werden ausgelassen.

Der Optionenbutton rechts oben bleibt beim Scrollen an derselben Stelle und öffnet den gemeinsamen Kristalldialog. Dieser zeigt je nach Ebene nur passende Optionen: „Alle Klassen“ in der Klassenauswahl, zusätzlich „Ganze Klasse“ in der Schülerauswahl und zusätzlich „Nur Schüler“ in einer Akte. Escape, Hintergrundklick und Abbrechen schliessen den Dialog und geben den Tastaturfokus an den Optionenbutton zurück. Ein Klassenexport schreibt die Dokumente in den gewählten Zielordner; der Gesamtexport erstellt dort einen Ordner je Klasse. Wiederholte Exporte ergänzen einen Dateinamenssuffix. Jede Person erhält eine separate A4-PDF mit vollständig ausgeklappten Beurteilungen und Seitenzahlen. Vorhandene Exportdateien bleiben erhalten.

Über dem Lehrerbewertungsraster stehen die erfassten Sessiondaten zur Mitarbeit des Schülers. Nach vollständiger Bewertung erscheint unter den Kommentaren ein Notenvorschlag. Alle Kriterien zählen gleich; „Falsch, unbefriedigend oder nicht ausreichend“ und „Originell, aber unpassend“ zählen umgekehrt. Die Skala 1–5 wird linear auf 1–6 abgebildet und auf eine Dezimalstelle gerundet. Die Lehrperson darf die Note manuell ändern oder erneut den Vorschlag übernehmen. Entwürfe bewahren auch die manuelle Note.

Nach einem unerwarteten Ende oder protokollierten Absturz/Hänger meldet die App beim nächsten Start den Vorfall über das gemeinsame Meldungssystem. Bei eingerichteter Brevo-Verbindung wird das bereinigte technische Protokoll automatisch an support@akzuwo.ch gesendet; fehlgeschlagene Sendungen bleiben für einen späteren Versuch erhalten. Im Protokollmenü lassen sich die lokalen Crashprotokolle öffnen. Bei blockiertem oder abgestürztem Renderer bietet ein nativer Wiederherstellungsdialog Warten oder Neuladen; er weist auf mögliche ungespeicherte Eingaben hin.


## Gemeinsame Zurück-Regel

Für neue und überarbeitete Seiten steht „Zurück“ frei über dem Titel: keine Pill, kein Glasmaterial, keine Hintergrundfläche und kein Rahmen. Die linke Kante des **Z** von „Zurück“ liegt exakt auf der linken Textkante des Seitentitels. Links ausserhalb dieser Textachse steht ein kleiner, feiner Pfeil nach links. Der Pfeil verschiebt weder die Beschriftung noch den Titel. Zurück bleibt ein nativer, per Tastatur bedienbarer Button mit erkennbarem Fokus und ausreichend grosser Trefferfläche. In den Schülerakten ist diese Regel umgesetzt; bestehende andere Seiten werden bei ihrer nächsten Überarbeitung angeglichen.


## Gemeinsame Fragedialoge und Beenden (17. November 2026)

Zentrale Bestätigungen verwenden die kompakte Kristalllinse und die matten semantischen Aktionen gemäss «Kompakte Bestätigungen» unten. Hervorhebung und Anfangsfokus sind unabhängig. Keine Dialogsymbole, keine abgetrennte Fussfläche und keine X-Buttons.

`public/questions.js` liefert alle einfachen Entscheidungen über dieselbe Funktion. Die Bestätigungen für Sessionende, App-Schliessen, Resultatversand, Rundenlöschen und KI-Entfernen verwenden sie. Formulare, Migrationen mit Datenvorschau und fachliche Eingabedialoge behalten ihre spezialisierten Inhalte. Escape und Hintergrundklick bedeuten immer Abbrechen; Tab und Shift+Tab bleiben im Dialog. Der Hintergrund ist währenddessen inert, danach wird der vorherige Fokus wiederhergestellt. Fragen warten aufeinander und lösen pro Entscheidung genau einmal auf. Bewegung bleibt in `uiMotion.js`, Reduced Motion erhalten.

Ohne gespeicherte Repetitionsnote verlangt das Sessionende eine ausdrückliche Zusatzbestätigung; Auswahl und Joker zählen nicht als Note. Bei einer laufenden Repetition wird zuerst „Note erfassen“ oder „Ohne Note beenden“ angeboten. Die Noteneingabe bleibt erhalten. Nach „Note erfassen“ setzt nur eine bestätigte Speicherung derselben Repetition und Session den ursprünglichen Beendigungsvorgang fort. Ein Speicherfehler oder der Abbruch der Repetition verwirft diese Fortsetzung. Nach der ersten gespeicherten Note entfällt die Warnung für eine leere Session.


## Synchrones Scrollen und Touch (17. November 2026)

In den Einstellungen bewegen und verblassen Beschriftung, Slider, Schalterspur und Regler als gemeinsame Einheit. Die optische Glasfläche folgt im selben Bild, auch beim Umkehren der Scrollrichtung und beim Wechsel zu Reduced Motion. Die Klassenauswahl gehört zum Scrollinhalt des Klassenbereichs. Eine geöffnete Auswahlliste schliesst beim Scrollen.

Touch verwendet dieselbe flüssige Druckrückmeldung wie die Maus. Der zusätzliche rechteckige Chromium-Tap-Overlay ist appweit transparent; Tastaturfokus, native Aktivierung sowie Touch-Scrollen bleiben erhalten. Die Desktop-App erhält dadurch kein mobiles Layout.


## Schülerakte: Kontakt und Versand (17. November 2026)

Über der Zusammenfassung steht ausschliesslich die aktuelle E-Mail-Adresse. „Adresse bearbeiten“ steht als unterstrichene Textaktion ohne Pill linksbündig unter dem Hinweis. Sie öffnet einen zentrierten Kristalldialog mit dem Namen der Person und einem fokussierten E-Mail-Feld. „Abbrechen“, Escape und ein Klick auf den Hintergrund verwerfen die Eingabe und geben den Fokus zurück. Ungültige Adressen bleiben zur Korrektur im Dialog. Erst bestätigtes Speichern meldet Erfolg. Eine neue, zeitlich jüngste Schülerangabe ersetzt manuelle Änderungen. Frühere Adressen haben keine sichtbare Historienansicht und gelangen weder in die Aktenansicht noch in PDFs.

„Optionen“ im festen Seitenkopf bietet „PDF exportieren“ und „Per E-Mail senden“, jeweils mit den zum aktuellen Kontext passenden Umfängen Alle Klassen, Ganze Klasse und Nur Schüler. Vor dem Versand zeigt eine geschützte Vorschau Namen, Klassen und die aktuellen Einzeladressen. Fehlt eine gültige Adresse, bleibt der gesamte ausgewählte Versand gesperrt. Erst „Jetzt senden“ versendet jede Akte separat mit genau einem PDF-Anhang. Das Ergebnis nennt erfolgreiche und fehlgeschlagene Sendungen; „Nicht gesendete erneut prüfen“ nimmt erfolgreiche Empfänger aus der Wiederholung aus. Abbruch, Escape, Hintergrundklick und Fokusführung bleiben erhalten. Während des Versands zeigt der Optionenbutton den laufenden Vorgang; Meldungen verwenden die gemeinsame Benachrichtigungsfunktion.





## Kompakte Bestätigungen (16. Dezember 2026)

Die zentrale `questions.js`-Komponente verwendet weiterhin denselben Kristallcontainer und dieselbe Dialogbewegung, Fokusfalle, Warteschlange und Abbruchbehandlung. Bestätigungen sind 390 px breit, haben 26 px Innenabstand, 10 px zwischen Titel und Beschreibung und 34 px vor den Aktionen. Die zwei gleich breiten Buttons stehen mit 12 px Abstand nebeneinander und haben 10 px Radius. Die längere Beschriftung bestimmt beim Umbruch die gemeinsame Höhe ab mindestens 42 px. Destruktive Aktionen wie «Beenden», «Ohne Note beenden» und «Beenden und schliessen» sind kräftig rot mit weisser Schrift und leuchten beim Hovern rot. Der Anfangsfokus bleibt auf der sicheren Aktion. «Session beenden?» verwendet «Fortsetzen» und «Beenden». Komplexe Inhaltsmodals behalten ihre individuellen Grössen.

## Klassenpunkte und persönliche Links

«Mündliche Punkte» öffnet direkt in der Klassenauswahl unter «Mündliche Mitarbeit» eine Tabelle mit allen Namen, datierten Punktwerten je Unterrichtsstunde, Anzahl und Mittelwert. Fehlende Bewertungen erscheinen als Strich. Der feste Titel und «Zurück» bleiben beim Scrollen stehen.

«Persönliche Links» steht in offenen Runden neben dem Klassenlink. Die Liste zeigt pro Zeile den Namen, ein auswählbares Linkfeld, die SLUZ-Adresse und den Status des Direktversands. Vor der ersten Sendung lassen sich alle Namen und Links als JSON kopieren. Der Bestätigungsdialog nennt Runde und Anzahl und fokussiert zuerst «Abbrechen».

Die separate Schülerumfrage zeigt bei persönlichen Links und neuen SLUZ-Runden «SLUZ-E-Mail-Adresse» samt Hinweis auf die Schuladresse. Bei älteren Klassenlinks lautet das Feld «E-Mail-Adresse». Die bestehende Adressregel bleibt auch nach dem Wiederöffnen erhalten.
