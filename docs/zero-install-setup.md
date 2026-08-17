# Zero-Install-Setup unter Windows ohne Administratorrechte

## Voraussetzung

Auf dem PC wird keine zusätzliche Software installiert. Benötigt werden nur:

- ein Browser,
- Outlook Web oder New Outlook,
- die Möglichkeit, ein benutzerdefiniertes Outlook-Add-in per XML zu sideloaden,
- eine HTTPS-Adresse, unter der die statischen Projektdateien erreichbar sind.

## Empfohlener Testhost: GitHub Pages

GitHub Pages kann statische HTML-, CSS- und JavaScript-Dateien über HTTPS bereitstellen. Die Einrichtung kann vollständig im Browser erfolgen.

### 1. Repository im Browser anlegen

1. Auf GitHub anmelden.
2. Ein neues Repository anlegen, z. B. `outlook-graph-access-probe`.
3. Repository für den Test auf `Public` setzen, falls GitHub Pages im verwendeten Tarif dies erfordert.
4. Die Ordner `src` und `assets` sowie die statischen Dateien aus diesem Projekt über die GitHub-Weboberfläche hochladen.
5. `package.json`, Node.js oder Build-Schritte sind nicht erforderlich.

### 2. GitHub Pages einschalten

1. Repository → `Settings`.
2. `Pages` öffnen.
3. Als Quelle die Bereitstellung aus einem Branch auswählen.
4. Branch `main` und Ordner `/ (root)` auswählen.
5. Speichern.
6. Warten, bis GitHub die HTTPS-Adresse anzeigt.

Beispiel:

`https://BENUTZERNAME.github.io/outlook-graph-access-probe`

### 3. Erreichbarkeit prüfen

Im Browser öffnen:

`https://BENUTZERNAME.github.io/outlook-graph-access-probe/src/taskpane.html`

Außerhalb von Outlook ist dort möglicherweise kein Mailbox-Kontext vorhanden. Entscheidend ist zunächst nur, dass die Seite geladen wird.

### 4. Manifest auf Hostadresse umstellen

In `manifest.template.xml` jedes Vorkommen von:

`__HOST_BASE_URL__`

ersetzen durch die HTTPS-Basisadresse ohne abschließenden Slash, z. B.:

`https://BENUTZERNAME.github.io/outlook-graph-access-probe`

Die fertige Datei als `manifest.xml` speichern.

Alternativ kann `manifest-builder.html` verwendet werden. Falls der Browser beim lokalen Öffnen den Zugriff auf `manifest.template.xml` blockiert, die Ersetzung einfach mit dem Windows-Editor durchführen.

### 5. Manifest sideloaden

Das erzeugte `manifest.xml` wie beim bereits bestandenen Custom-Add-in-Test in Outlook unter den benutzerdefinierten Add-ins laden.

### 6. Entra-App registrieren

Danach `entra-setup.md` abarbeiten. Für NAA ist insbesondere der SPA-Redirect/Broker-Redirect zu konfigurieren.

### 7. Client ID und Tenant ID im Add-in speichern

Taskpane öffnen und unter `Entra-Konfiguration` eintragen:

- Application / Client ID
- Directory / Tenant ID

Dann `Konfiguration speichern`.

Keine Client Secrets eintragen oder erzeugen.

### 8. Testreihenfolge

1. Umgebung prüfen
2. Mit Microsoft anmelden / `User.Read`
3. `Mail.Read` testen
4. Nachrichten abrufen
5. Nachricht auswählen und vollständig öffnen
6. Pagination testen
7. Mailordner testen
8. Diagnosebericht exportieren

## Keine lokale Kommandozeile erforderlich

Die Befehle `npm install` und `npm start` gehören **nicht** zu dieser Edition und dürfen ignoriert werden.
