# Selbstbeurteilung im Repetierer

Der Worker liefert die Umfrage unter `/app/services/repetierer/`, die öffentliche Abgabe und die Lehrpersonen-API aus. Die Quellen enthalten die D1-Migrationen, die Weboberfläche und das optionale Mailmodul. Die Beispielkonfiguration enthält keine produktiven Routen oder Zugänge.

## Lokal testen

Im Projektstamm nach `npm ci` den Befehl `node --test cloudflare/test/invitations.cjs` ausführen. Er startet Wrangler lokal mit einer eigenen Datenbank und temporären Testzugängen. Es werden keine E-Mails verschickt.

Für einen manuellen Start mit leerer Datenbank im Projektstamm

```sh
npx wrangler d1 migrations apply repetierer-assessment --local --config cloudflare/wrangler.example.jsonc
npx wrangler dev --local --config cloudflare/wrangler.example.jsonc
```

Der Endpunkt `/app/services/repetierer/api/health` prüft die Datenbankverbindung. Eine Lehrperson benötigt ein zufälliges Zugangstoken. In `teachers.token_hash` steht ausschliesslich der SHA-256-Hash. Die Verwaltung der Zugänge und die produktive Wrangler-Konfiguration liegen ausserhalb dieses Quellcodes. Für den optionalen Mailversand ist ein privates Secret `BREVO_API_KEY` und ein beim Anbieter freigeschalteter Absender erforderlich.

## Persönliche Einladungen

Vor der Verwendung müssen alle vier D1-Migrationen in Reihenfolge angewendet sein. `0003_invitations.sql` ergänzt die Einladungen und eine optionale Zuordnung pro Antwort. `0004_email_policy.sql` speichert die Adressregel pro Runde. Beide Migrationen lassen alte Antworten und deren Reihenfolge erhalten.

Die Lehrperson registriert je Runde über `PUT api/teacher/rounds/{id}/invitations` ein JSON-Objekt mit dem Feld `hashes` und je einem SHA-256-Hash in Kleinbuchstaben. Die Namenszuordnung bleibt lokal.

Die Umfrage liest den persönlichen Code aus dem URL-Fragment und sendet ihn im Header `X-Repetierer-Invitation` an `GET api/public/invitation` und `POST api/public/invitation/responses`. Die Lehrperson erhält beim Abruf `invitationHash`. Ein Link ermöglicht eine Abgabe während einer offenen Runde. Wer den Link kennt, kann ihn verwenden. Die Prüfung auf `@sluz.ch` bestätigt keinen Postfachbesitz.

Der bisherige Klassenlink mit `?round=` bleibt verfügbar. Vorhandene Runden und ältere Clients ohne `emailPolicy` verwenden die bisherige Adressprüfung. Bei neuen Runden mit `"emailPolicy":"sluz"` und bei allen persönlichen Links akzeptiert der Worker nur Schuladressen. Das Formular übernimmt die Regel aus `round.sluzOnly`. Beim Wiederöffnen bleibt sie unverändert.

Betreiberdaten, reale Mailadressen, Schlüssel, Datenbanken, Profile und Versandlisten gehören nie ins Repository.
