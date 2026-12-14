# outlook-claude

Statische Seite eines privaten Outlook-Add-ins (Claude-Spalte neben der Mail).
Enthält keine Daten, Passwörter oder Tokens. Anmeldung und Daten laufen ausschließlich über das Microsoft-Konto des Nutzers.

- `taskpane.html`: Oberfläche des Add-ins
- `manifest.xml`: Manifest zum Hinzufügen in Outlook
- `msal-browser.min.js`: Microsoft Authentication Library (@azure/msal-browser 5.29.1, MIT)
- `_src/`: Quelle und Build-Skript
