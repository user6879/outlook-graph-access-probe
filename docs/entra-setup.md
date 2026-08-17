# Microsoft Entra – Schritt-für-Schritt-Konfiguration

## Ziel

Eine eigene öffentliche Single-Page-App-Registration für den lokalen Outlook-NAA-Test anlegen. Es wird **kein Client Secret** verwendet.

## Schritt 1 – Entra Admin Center / Azure Portal öffnen

Mit dem Microsoft-365-Konto anmelden und zu **Microsoft Entra ID → App registrations** wechseln.

Falls **New registration** nicht verfügbar ist, darf daraus noch kein technisches No-Go abgeleitet werden. In diesem Fall muss ein Administrator die Registrierung anlegen oder die entsprechende Tenant-Einstellung prüfen.

## Schritt 2 – Neue App registrieren

**New registration** auswählen.

Empfohlener Name:

```text
Outlook Graph Access Probe
```

### Supported account types

Für einen kontrollierten Firmentenant-Test ist ein Single-Tenant-Modell am eindeutigsten:

```text
Accounts in this organizational directory only
```

Wenn der Test ausdrücklich mandantenübergreifend erfolgen soll, kann stattdessen die von Microsoft für NAA-Beispiele verwendete Multi-Tenant-Option inklusive persönlicher Microsoft-Konten gewählt werden. Wichtig ist, dass `Entra-Konfiguration im Taskpane` und die App-Registration zueinander passen.

## Schritt 3 – SPA Broker Redirect eintragen

Plattform:

```text
Single-page application (SPA)
```

Redirect URI:

```text
brk-multihub://localhost:3000
```

Dieser Redirect ist der zentrale NAA-Broker-Redirect. Nur den Origin verwenden, keinen Pfad wie `/src/taskpane.html` anhängen.

Registrierung abschließen.

## Schritt 4 – IDs kopieren

Auf der Overview-Seite kopieren:

- **Application (client) ID**
- **Directory (tenant) ID**

Danach `Entra-Konfiguration im Taskpane` öffnen.

Eintragen:

```javascript
clientId: 'HIER-DIE-APPLICATION-CLIENT-ID',
tenantId: 'HIER-DIE-DIRECTORY-TENANT-ID',
```

Für einen Multi-Tenant-Test kann `tenantId: 'common'` bleiben.

## Schritt 5 – Authentication prüfen

**Manage → Authentication** öffnen.

Unter **Single-page application** muss vorhanden sein:

```text
brk-multihub://localhost:3000
```

Für diese Phase wird kein Client Secret und kein Web-Backend-Redirect benötigt.

## Schritt 6 – Microsoft Graph API Permissions

**Manage → API permissions → Add a permission → Microsoft Graph → Delegated permissions**.

Hinzufügen:

```text
User.Read
Mail.Read
```

Keine Application Permissions hinzufügen.

Keine weiteren Mail-, Kalender- oder Directory-Berechtigungen hinzufügen.

## Schritt 7 – Consent-Status dokumentieren

Nicht vorschnell **Grant admin consent** ausführen, wenn gerade geprüft werden soll, ob normaler User Consent erlaubt ist. Der Test ist diagnostisch wertvoller, wenn zunächst der reale Tenant-Zustand beobachtet wird.

Mögliche Ergebnisse:

- Benutzer kann `User.Read` genehmigen.
- Benutzer kann auch `Mail.Read` genehmigen.
- `Mail.Read` benötigt Admin Consent.
- Benutzer-Consent ist tenantweit deaktiviert.
- Conditional Access blockiert den Flow.

Wenn ein Administrator später freigibt, Test erneut durchführen und beide Diagnoseexports aufbewahren.

## Schritt 8 – Client Secret ausdrücklich nicht erzeugen

Dieses Projekt ist ein Browser-/Outlook-Add-in und verwendet NAA/MSAL als Public Client. Ein Client Secret im ausgelieferten JavaScript wäre kein Secret und ist deshalb verboten.

## Schritt 9 – Starten

```bash
npm install
npm start
```

Danach das `manifest.xml` in Outlook sideloaden.

## Schritt 10 – NAA Capability zuerst prüfen

Im Taskpane **Umgebung prüfen** auswählen.

Erwartet:

```text
Nested App Authentication  PASS
```

Falls `FAIL`, noch keine Tenant-Sperre ableiten. Zuerst prüfen, ob ein aktuelles Outlook Web/New Outlook verwendet wird.

## Schritt 11 – Berechtigungen getrennt testen

Zuerst:

```text
Mit Microsoft anmelden / User.Read
```

Erwartet:

```text
Entra Login  PASS
User.Read    PASS
GET /me     PASS
```

Danach separat:

```text
Mail.Read testen
```

Dadurch lässt sich ein allgemeines Identity-Problem von einer Mail-spezifischen Richtlinie unterscheiden.
