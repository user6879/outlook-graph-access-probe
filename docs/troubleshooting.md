# Troubleshooting

## CONFIG_CLIENT_ID_MISSING

`Entra-Konfiguration im Taskpane` enthält noch den Platzhalter. Application (client) ID aus der Entra-App eintragen und *(in der Zero-Install-Edition nicht erforderlich)* neu ausführen.

## NAA_UNSUPPORTED / Nested App Authentication FAIL

Bedeutung: `Office.context.requirements.isSetSupported('NestedAppAuth', '1.1')` liefert false.

Vorgehen:

1. Outlook Web oder aktuelles New Outlook testen.
2. sicherstellen, dass das Add-in wirklich in Outlook und nicht nur direkt im Browser geöffnet ist.
3. Outlook/Office aktualisieren, falls Desktop-Client verwendet wird.
4. Noch kein Tenant-NO_GO ableiten.

## MSAL_INITIALIZATION_FAILED

Prüfen:

- Client ID korrekt?
- Tenant ID korrekt?
- SPA Broker Redirect exakt `brk-multihub://localhost:3000`?
- Add-in tatsächlich unter `https://localhost:3000` geladen?

## CONSENT_REQUIRED

Interaktion ist erforderlich. Der Code versucht nach dem Silent Flow automatisch den NAA-Popup-Flow.

## ADMIN_CONSENT_REQUIRED

Das ist zunächst `CONDITIONAL_GO`, nicht `NO_GO`.

Erforderlich: Administrator muss prüfen, ob delegiertes `Mail.Read` für diese App genehmigt werden kann.

## USER_CONSENT_BLOCKED

Tenant-Richtlinie verhindert Benutzer-Consent. Administrator muss den Consent-Workflow beziehungsweise die App-Freigabe prüfen.

## USER_DECLINED

Benutzer hat die interaktive Zustimmung abgebrochen oder verweigert. Erneut testen und bewusst zustimmen, sofern zulässig.

## CONDITIONAL_ACCESS_BLOCKED / AADSTS53003

Conditional Access verhindert den aktuellen Versuch. Administrator muss Sign-in Logs und die betroffene Richtlinie prüfen. Daraus allein folgt noch kein endgültiges Projekt-No-Go.

## AADSTS50076

Typischerweise ist zusätzliche Authentifizierung/MFA erforderlich. Interaktiven Flow abschließen. Falls die Organisation den Flow blockiert, Conditional-Access-/Sign-in-Logs prüfen.

## AADSTS65001

Zustimmung/Interaktion erforderlich oder für die App noch nicht erfolgt. Die genaue Error Description und Correlation ID im Export verwenden.

## GRAPH_UNAUTHORIZED – HTTP 401

Prüfen:

- Token abgelaufen?
- falscher Audience/Scope?
- Graph-Aufruf nach erfolgreichem Token-Test wiederholen.

Kein Endlos-Retry.

## GRAPH_FORBIDDEN – HTTP 403

Prüfen:

- `Mail.Read` wirklich im Token vorhanden?
- Exchange-Online-Mailbox vorhanden/lizenziert?
- Tenant-/Mailbox-Richtlinie?
- Graph Error Code und Request ID sichern.

Ein 403 allein wird nicht automatisch als endgültiges NO_GO gewertet.

## GRAPH_THROTTLED – HTTP 429

Die Probe zeigt `Retry-After` im Graph-Diagnosesatz an und führt absichtlich keinen aggressiven automatischen Retry durch. Nach Ablauf manuell erneut testen.

## GRAPH_NETWORK_ERROR

Prüfen:

- `graph.microsoft.com` erreichbar?
- Proxy/Firewall?
- Browser-/WebView-Netzwerkfehler?
- Content Security Policy?

## GRAPH_MAILBOX_ACCESS_FAILED

Prüfen:

- Exchange-Online-Postfach vorhanden?
- Benutzerkonto stimmt mit dem erwarteten Postfach überein?
- Mailbox provisioniert?
- Graph Request ID im Microsoft-Support-/Admin-Kontext verwenden.

## Pagination FAIL / keine nextLink

Wenn weniger als eine weitere Seite existiert, gibt Graph keine `@odata.nextLink` zurück. Für den Gate-Test ein Postfach mit mehr als zehn Nachrichten verwenden. Die Probe lädt absichtlich nicht das komplette Postfach.

## HTML-Mail wird anders dargestellt

Aktive Inhalte, Links, externe Bilder und Event-Handler werden aus Sicherheits- und Datenschutzgründen vor der Testanzeige entfernt. Der Body-Inhalt bleibt lesbar; der Diagnoseexport enthält keinen vollständigen Body.
