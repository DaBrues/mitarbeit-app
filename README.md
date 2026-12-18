# Mitarbeit

Web-App zum Bewerten der sonstigen Mitarbeit pro Stunde, ohne Microsoft-Anmeldung und ohne Server.

**Keine Schülerdaten in diesem Repository.** Namen, Kurse und Bewertungen liegen nur in den Excel-Dateien im eigenen OneDrive und als Zwischenspeicher auf dem eigenen Gerät.

## So läuft es

1. In der App „Kurs hinzufügen“ tippen und in OneDrive die Kursdatei wählen. Die App liest Kurs, Fach, Schülerliste und Quartal.
2. Stunde erfassen: Anwesenheit (da / k), Bewertung (++ bis --) und Besonderheiten.
3. „Sichern“ tippen, im Teilen-Menü „In Dateien sichern“ wählen und den gemeinsamen Ordner `Aktualisierungsdatei` auswählen (einer für alle Kurse, z. B. `Notenmanagement/Aktualisierungsdatei`).
4. In Excel auf den Knopf „Aktualisieren“ klicken (oder die Datei öffnen). Das Makro sucht den Ordner neben der Kursdatei und bis zu drei Ordner darüber und liest nur Dateien des eigenen Kurses (Spalte `Kurs` = `Start!D5`). Die Stunden landen in der Tabelle `SoMi`; eingelesene Dateien wandern nach `Aktualisierungsdatei/eingelesen`. Doppelte Zeilen (gleiche Eintrags-ID) werden übersprungen.

## Dateien

- `index.html`, `app.js`, `style.css`, `sw.js`, `manifest.webmanifest`: die App (offline nutzbar, Face-ID-Sperre optional)
- `xlsx.mini.min.js`: SheetJS 0.18.5 zum Lesen der Kursdatei (Apache-2.0)
- `Aktualisieren.bas`: das Excel-Makro
- `einrichten.ps1`: baut Makro und Knopf in Kursdateien ein und speichert sie als `.xlsm`
- `makro-austauschen.ps1`: ersetzt das Makro in vorhandenen `.xlsm`-Kursdateien durch die neue Fassung

## Aufbau einer Kursdatei

| Stelle | Inhalt |
| --- | --- |
| `Start!D5` | Kurs |
| `Start!D7` | Fach (enthält es „Sport“, zeigt die App die Sport-Knöpfe) |
| `Start!C13:E48` | Nachname, Vorname, Status (`beurlaubt` wird ausgelassen) |
| `'Sonstige Mitarbeit'!D4` | Aktuelles Quartal |
| Tabelle `SoMi` | Datum, Quartal, Nachname, Vorname, Anwesend, Bewertung, Besonderheit, Eintrags-ID |

CSV-Format der App: UTF-8, Trennzeichen `;`, Datum als `JJJJ-MM-TT`.
