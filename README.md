# Mitarbeit

Web-App zum Bewerten der sonstigen Mitarbeit pro Stunde. Sie liest Kurse und Schülerlisten aus Excel-Dateien im eigenen OneDrive und hängt pro Stunde Zeilen an die Tabelle `SoMi` im Reiter „Sonstige Mitarbeit“ an.

- **Keine Schülerdaten in diesem Repository.** Namen, Kurse und Bewertungen liegen nur im OneDrive der Lehrkraft und als Zwischenspeicher auf dem eigenen Gerät.
- Anmeldung über Microsoft (privates Konto), Zugriff über Microsoft Graph (`Files.ReadWrite`).
- Ohne Netz werden Stunden auf dem Gerät gepuffert und später gesendet.
- Optionale Sperre mit Face ID / Touch ID.

## Aufbau einer Kursdatei

| Stelle | Inhalt |
| --- | --- |
| `Start!D5` | Kurs |
| `Start!D6` | Schuljahr |
| `Start!D7` | Fach (enthält es „Sport“, zeigt die App die Sport-Knöpfe) |
| `Start!C13:E48` | Nachname, Vorname, Status (`beurlaubt` wird ausgelassen) |
| `'Sonstige Mitarbeit'!D4` | Aktuelles Quartal |
| Tabelle `SoMi` | Datum, Quartal, Nachname, Vorname, Anwesend, Bewertung, Besonderheit, Eintrags-ID |
