# Phase-1 Test Procedure

## Vorbedingungen

- Entra-App nach `entra-setup.md` konfiguriert.
- `Entra-Konfiguration im Taskpane` enthält die richtige Client ID und Tenant ID.
- *(in der Zero-Install-Edition nicht erforderlich)* läuft.
- Manifest ist sideloaded.
- Testpostfach enthält idealerweise deutlich mehr als zehn Nachrichten.

## T01 – Umgebung

**Umgebung prüfen** auswählen.

Erwartete Mindestwerte:

```text
Outlook Add-in             PASS
Office.js                  PASS
Mailbox Context            PASS
Nested App Authentication  PASS
```

Bei NAA FAIL: Ergebnis sichern und in einem aktuellen Outlook Web/New Outlook wiederholen.

## T02 – User.Read / Identity

**Mit Microsoft anmelden / User.Read** auswählen.

Erwartet:

```text
Entra Login   PASS
User.Read     PASS
GET /me       PASS
```

Der Token selbst darf nirgends sichtbar sein. Nur sichere Metadaten wie Scopes, Tenant ID, Objekt-ID und Ablaufzeit dürfen erscheinen.

## T03 – Mail.Read

**Mail.Read testen** auswählen.

Erwartet:

```text
Mail.Read PASS
```

Entscheidend ist nicht, dass `Mail.Read` angefordert wurde, sondern dass es im `scp`-Claim des tatsächlich erhaltenen Access Tokens vorhanden ist.

## T04 – Nachrichten

**Nachrichten abrufen** auswählen.

Erwartet bei mindestens zehn vorhandenen Nachrichten:

- HTTP 200
- bis zu 10 Nachrichten sichtbar
- `GET /me/messages` PASS
- `@odata.nextLink` vorhanden, wenn weitere Nachrichten verfügbar sind

## T05 – Nachrichtendetail

Eine Nachricht auswählen und **Ausgewählte Nachricht öffnen** auswählen.

Prüfen:

- ID
- Subject
- Sender
- From
- ToRecipients
- CcRecipients
- ReceivedDateTime
- SentDateTime
- IsRead
- HasAttachments
- BodyPreview
- Body
- Body Content Type
- InternetMessageId, sofern geliefert

Der Body wird nur im UI angezeigt. HTML wird sanitisiert und in einem sandboxed iframe dargestellt.

## T06 – Pagination

**Pagination testen** auswählen.

Die Anwendung verwendet die von Graph zurückgegebene vollständige `@odata.nextLink` unverändert.

Erwartet:

```text
Page 1 PASS
Page 2 PASS
```

Falls keine `@odata.nextLink` existiert, kann der Pagination-Nachweis nicht erbracht werden. Das ist kein technischer Graph-Fehler, erfüllt aber das GO-Gate noch nicht.

## T07 – Mailordner

**Mailordner testen** auswählen.

Erwartet: HTTP 200 und Root-Mailfolder. Je nach Mailbox sollten Standardordner wie Inbox, Sent Items, Drafts oder Deleted Items sichtbar sein.

Keine rekursive Traversierung in Phase 1.

## T08 – Diagnoseexport

**Diagnose exportieren** auswählen.

Dateiname:

```text
outlook-graph-access-probe-YYYY-MM-DD-HH-mm-ss.json
```

Prüfen, dass der Export **nicht** enthält:

- Access Token
- Refresh Token
- Cookies
- Client Secret
- vollständige Mail-Bodies

## Endentscheidung

### GO

Nur wenn:

```text
NAA PASS
Login PASS
Mail.Read im Token PASS
/me/messages PASS
Message Body PASS
Pagination PASS
```

### CONDITIONAL_GO

Typische Fälle:

- Admin Consent erforderlich
- User Consent blockiert
- Conditional Access muss administrativ bewertet werden
- NAA im aktuell getesteten Host nicht verfügbar

### NO_GO

Ein endgültiges NO_GO muss manuell/administrativ bestätigt werden, wenn nachgewiesen ist, dass `Mail.Read` für die eigene Anwendung nicht genehmigt werden kann und kein realistischer Freigabepfad besteht. Die Probe setzt einen unbekannten 403- oder Consent-Fehler deshalb absichtlich nicht automatisch auf NO_GO.
