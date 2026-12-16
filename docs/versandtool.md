# Versandtool für persönliche Selbstbeurteilungen

Das separate Tool übernimmt die Zwischenablage aus **Mündliche Mitarbeit → Klasse → Runde → Persönliche Links → Liste als JSON kopieren**. Die Daten enthalten weder E-Mail-Adressen noch einen Lehrpersonenschlüssel.

## Eingabe

JSON in UTF-8. `version` ist die Zahl 1. `className` und `roundTitle` sind Texte. Jedes Element von `recipients` enthält genau einen Namen aus der Klassenliste und einen vollständigen Link. Die Reihenfolge hat keine Bedeutung.

```json
{
  "version": 1,
  "className": "Klasse A",
  "roundTitle": "Herbstsemester",
  "recipients": [
    {
      "name": "Anna Beispiel",
      "link": "https://schule.example/app/services/repetierer/#invite=AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"
    }
  ]
}
```

Die Beispieldomain und der Code sind Platzhalter.

## Ablauf

1. Version, Pflichtfelder und eindeutige Links prüfen. Nur HTTPS, einen zugelassenen Umfragehost und den Pfad `/app/services/repetierer/` akzeptieren. Der Wert von `invite` besteht aus 43 Zeichen aus `A–Z a–z 0–9 _ -`. Links nie zum Testen aufrufen.
2. Namen und Klasse im SLUZ-Adressbuch nachschlagen. Bei mehreren Treffern, gleichen Namen, fehlenden oder doppelten Adressen die betroffenen Einträge vor dem Versand manuell klären. Keine Adresse erraten.
3. Nur einzelne Schuladressen mit der exakten Domain `@sluz.ch` akzeptieren. Die Adresse als `email` im **Fragment** ergänzen. Den Einladungscode unverändert lassen.

```js
const url = new URL(recipient.link)
const fragment = new URLSearchParams(url.hash.slice(1))
fragment.set('email', address.trim().toLowerCase())
url.hash = fragment.toString()
const personalLink = url.href
```

Beispiel für das Ende der URL
```text
#invite=AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA&email=anna_beispiel%40sluz.ch
```

4. Vor dem Versand eine Empfängervorschau bestätigen lassen. Pro Person eine eigene E-Mail mit dem vollständigen Link verschicken. Keine Sammelmail, keine Linkverkürzung, kein Klicktracking. Das Fragment muss erhalten bleiben.
5. Erfolg oder Fehler pro Person anzeigen. Bei Wiederholung erfolgreiche und unklare Sendungen überspringen. Links und Adressen vertraulich behandeln und keine Codes protokollieren.

Die Adresse ist im Formular vorausgefüllt und kann dort korrigiert werden. Erst eine abgegebene und synchronisierte Antwort übernimmt die Adresse in den Repetierer. Es gibt keinen Rückkanal vom Versandtool und keinen gemeinsamen Versandstatus. Pro Runde nur einen Versandweg verwenden.
