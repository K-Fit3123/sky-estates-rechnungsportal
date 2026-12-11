# Sky Estates AG – Rechnungsportal (Version 2.1)

Web-App für Handy und PC: Rechnungsübersicht, Rechnung erfassen (Kamera, Drag & Drop, QR-Rechnung wird gelesen), AEK-Konto-Dashboard mit Kontostand und monatlichen Kontoauszügen. Alles wird in SharePoint gespeichert:

Finanzen › Freigegebene Dokumente › Intern › Sky Estates AG
- Rechnungen/<Jahr>/…pdf
- AEK Kontoauszüge/<Jahr>/<Jahr-Monat>_…_Kontoauszug.pdf
- _Portal/daten.json (Liste, Status, Kontostände)

## 1. Auf Netlify veröffentlichen
Wichtig: Die Serverfunktion (Anmeldung + SharePoint) wird bei «Drag & Drop» NICHT mitgeliefert. Deshalb per Netlify CLI oder GitHub veröffentlichen:
- CLI: im Ordner `npx netlify-cli deploy --prod` ausführen (beim ersten Mal Site wählen/anlegen).
- oder: Ordner in ein privates GitHub-Repository legen und in Netlify «Import from Git» wählen.

## 2. Umgebungsvariablen in Netlify
Site configuration → Environment variables:

| Name | Wert |
|---|---|
| APP_USER | Benutzername fürs Portal |
| APP_PASSWORD | Passwort fürs Portal |
| APP_SECRET | lange Zufallszeichenkette (z.B. 40 Zeichen) |
| MS_TENANT_ID | Verzeichnis-ID (Mandant) |
| MS_CLIENT_ID | Anwendungs-ID (Client) der App-Registrierung |
| MS_CLIENT_SECRET | Wert des geheimen Clientschlüssels |
| SP_SITE | kolumbusfreizeitsportag.sharepoint.com:/sites/Finanzen |
| SP_BASE_FOLDER | Intern/Sky Estates AG |

Die App-Registrierung braucht die Graph-Anwendungsberechtigung `Sites.ReadWrite.All` (oder `Sites.Selected` mit Freigabe nur für die Website «Finanzen») mit Administratorzustimmung. Gleiches Vorgehen wie in der Anleitung «SharePoint mit dem K-Fit Intern Dashboard verknüpfen» – die dortige App-Registrierung kann wiederverwendet werden, wenn sie auf die Website «Finanzen» schreiben darf.

Nach dem Setzen der Variablen einmal neu veröffentlichen. Oben rechts im Portal steht dann «SharePoint» mit grünem Punkt.

## Ohne Serverfunktion
Läuft das Portal ohne Serverfunktion (z.B. Vorschau), bleiben die Daten nur im Browser und oben steht «Vorschau».
