# Outlook Graph Access Probe – Zero-Install Edition

Version: **1.0.1-rc-phase1-zero-install**

## Ziel

Technischer Go-/No-Go-Test für delegierten Microsoft-Graph-Zugriff `Mail.Read` aus einem eigenen sideloaded Outlook-Add-in.

## Wichtige Änderung gegenüber der ersten Lieferung

Auf dem Windows-PC wird **keine zusätzliche Software benötigt**:

- kein Node.js
- kein npm
- kein Visual Studio Code
- kein lokaler Webserver
- kein lokales HTTPS-Zertifikat
- kein Client Secret

Das Add-in besteht nur aus statischen HTML-, CSS- und JavaScript-Dateien. Diese müssen einmal auf einer HTTPS-Adresse veröffentlicht werden, weil Outlook ein Add-in aus einer Webadresse lädt. Geeignet ist z. B. GitHub Pages oder ein vorhandener statischer HTTPS-Webspace.

## Dateien

- `src/taskpane.html` – Add-in-Oberfläche
- `src/*.js` – Diagnose, NAA/MSAL und Graph
- `assets/*` – Icons
- `manifest.template.xml` – Manifest mit Platzhalter `__HOST_BASE_URL__`
- `manifest-builder.html` – optionaler lokaler Manifest-Helfer
- `docs/zero-install-setup.md` – Schritt-für-Schritt ohne lokale Installation
- `docs/entra-setup.md` – Entra-App-Registrierung
- `docs/test-procedure.md` – Gate-Test

## Authentifizierung

Die Anwendung nutzt MSAL.js mit Nested App Authentication. MSAL wird als ES-Modul direkt über HTTPS geladen. Auf dem Rechner wird dadurch kein Paket installiert.

Die `Application (client) ID` und `Directory (tenant) ID` werden im Taskpane eingegeben und nur im Browser-Speicher des Add-ins gespeichert. Es handelt sich nicht um Secrets.

## Sicherheitsgrenzen

Die Probe fordert nur delegierte Berechtigungen an:

- `User.Read`
- `Mail.Read`

Keine Schreibrechte und keine Application Permissions. Access Tokens und vollständige Mail-Bodies werden nicht in Diagnoseexporte geschrieben.

## Start

Siehe `docs/zero-install-setup.md`.
