import { APP_CONFIG, getIdentityConfig, saveIdentityConfig } from './config.js';
import { setLogSink, getLogEntries, clearLog, info, fail } from './logger.js';
import { checkEnvironment, getState, makeExport, assess } from './diagnostics.js';
import { loginIdentity, acquireMailRead, getLatestAccessToken, resetAuth } from './auth.js';
import { getMe, getMessages, getMessageDetail, testPagination, getMailFolders } from './graph.js';
import { downloadJson, timestampFilename } from './export.js';

let officeInfo = {};
let selectedMessageId = null;

Office.onReady(async (info) => {
  officeInfo = info || {};
  bindUi();
  loadConfigUi();
  setLogSink(renderLog);
  info(`${APP_CONFIG.appName} ${APP_CONFIG.version} loaded`);
  runEnvironmentCheck();
});

function bindUi() {
  byId('btn-config-save').addEventListener('click', () => {
    const saved = saveIdentityConfig(byId('config-client-id').value, byId('config-tenant-id').value);
    resetAuth();
    byId('config-status').textContent = saved.clientId ? 'Gespeichert.' : 'Client ID fehlt.';
    info('Entra configuration saved', { clientIdConfigured: !!saved.clientId, tenantId: saved.tenantId });
  });
  byId('btn-env').addEventListener('click', runEnvironmentCheck);
  byId('btn-login').addEventListener('click', wrap('Login/User.Read', async () => {
    const token = await loginIdentity();
    await getMe(token);
    renderAll();
  }));
  byId('btn-mailread').addEventListener('click', wrap('Mail.Read', async () => { await acquireMailRead(); renderAll(); }));
  byId('btn-messages').addEventListener('click', wrap('Messages', async () => {
    const token = requireMailToken();
    const result = await getMessages(token);
    renderMessages(result.messages);
    renderAll();
  }));
  byId('btn-detail').addEventListener('click', wrap('Message detail', async () => {
    if (!selectedMessageId) throw new Error('Zuerst eine Nachricht aus der Liste auswählen.');
    const data = await getMessageDetail(requireMailToken(), selectedMessageId);
    renderMessageDetail(data); renderAll();
  }));
  byId('btn-pagination').addEventListener('click', wrap('Pagination', async () => { await testPagination(requireMailToken()); renderAll(); }));
  byId('btn-folders').addEventListener('click', wrap('Mail folders', async () => { const f = await getMailFolders(requireMailToken()); renderFolders(f); renderAll(); }));
  byId('btn-export').addEventListener('click', () => {
    const report = makeExport(getLogEntries());
    downloadJson(timestampFilename('outlook-graph-access-probe'), report);
    renderAll();
  });
  byId('btn-log-copy').addEventListener('click', async () => { await navigator.clipboard.writeText(formatLog(getLogEntries())); });
  byId('btn-log-export').addEventListener('click', () => downloadJson(timestampFilename('outlook-graph-access-probe-log'), { log: getLogEntries() }));
  byId('btn-log-clear').addEventListener('click', clearLog);
}

function runEnvironmentCheck() { checkEnvironment(officeInfo); renderAll(); }
function requireMailToken() {
  const token = getLatestAccessToken();
  if (!token || !getState().identity?.token?.mailReadPresent) throw new Error('Zuerst „Mail.Read testen“ erfolgreich ausführen.');
  return token;
}

function wrap(label, fn) {
  return async () => {
    setBusy(true);
    try { await fn(); }
    catch (err) { fail(`${label} failed`, err?.classified || { error: err?.name, message: err?.message }); showTransientError(err?.classified?.category || err?.message || String(err)); renderAll(); }
    finally { setBusy(false); }
  };
}

function renderAll() {
  const s = getState();
  const rows = [
    ['Outlook Add-in', s.environment?.outlook?.status],
    ['Office.js', s.environment?.officeJs?.status],
    ['Mailbox Context', s.environment?.outlook?.mailboxContext ? 'PASS' : s.environment?.outlook?.status],
    ['Nested App Authentication', s.environment?.naa?.status],
    ['MSAL / NAA init', s.environment?.msal?.status],
    ['Entra Login', s.identity?.login?.status || 'NOT_TESTED'],
    ['User.Read', s.identity?.token?.userReadPresent ? 'PASS' : 'NOT_TESTED'],
    ['Mail.Read', s.identity?.token?.mailReadPresent ? 'PASS' : 'NOT_TESTED'],
    ['GET /me', s.graph?.me?.status || 'NOT_TESTED'],
    ['GET /me/messages', s.graph?.messages?.status || 'NOT_TESTED'],
    ['Pagination', s.graph?.pagination?.status || 'NOT_TESTED'],
    ['Selected message', s.graph?.selectedMessage?.status || 'NOT_TESTED'],
    ['Message body readable', s.graph?.selectedMessage?.bodyReadable ? 'PASS' : 'NOT_TESTED'],
    ['GET /me/mailFolders', s.graph?.mailFolders?.status || 'NOT_TESTED']
  ];
  const tbody = byId('capabilities'); tbody.textContent = '';
  for (const [name, statusRaw] of rows) {
    const status = statusRaw || 'NOT_TESTED'; const tr = document.createElement('tr');
    tr.append(cell(name)); const td = cell(status); td.className = `status ${status.toLowerCase()}`; tr.append(td); tbody.append(tr);
  }
  const a = assess(); byId('final-status').textContent = a.status; byId('final-status').className = `final ${a.status.toLowerCase()}`;
  byId('final-reason').textContent = a.reason || '';
  byId('admin-action').textContent = a.requiredAdministrativeAction ? `Erforderliche Aktion: ${a.requiredAdministrativeAction}` : '';
  byId('identity-json').textContent = JSON.stringify(s.identity, null, 2);
  byId('graph-json').textContent = JSON.stringify({ me: s.graph.me, messages: s.graph.messages, pagination: s.graph.pagination, selectedMessage: s.graph.selectedMessage, mailFolders: s.graph.mailFolders }, null, 2);
}

function renderMessages(messages) {
  const box = byId('message-list'); box.textContent = '';
  if (!messages.length) { box.textContent = 'Keine Nachrichten zurückgegeben.'; return; }
  messages.forEach((m, i) => {
    const button = document.createElement('button'); button.type = 'button'; button.className = 'message-row';
    button.textContent = `${i + 1}. ${m.subject || '(ohne Betreff)'} — ${m.from?.emailAddress?.name || m.from?.emailAddress?.address || '(unbekannt)'}`;
    button.addEventListener('click', () => { selectedMessageId = m.id; document.querySelectorAll('.message-row').forEach((x) => x.classList.remove('selected')); button.classList.add('selected'); byId('selected-message').textContent = m.subject || '(ohne Betreff)'; });
    box.append(button);
  });
}

function renderMessageDetail(m) {
  byId('detail-meta').textContent = JSON.stringify({
    id: m.id, subject: m.subject, sender: m.sender, from: m.from, toRecipients: m.toRecipients, ccRecipients: m.ccRecipients,
    receivedDateTime: m.receivedDateTime, sentDateTime: m.sentDateTime, isRead: m.isRead, hasAttachments: m.hasAttachments,
    bodyPreview: m.bodyPreview, bodyContentType: m.body?.contentType, internetMessageId: m.internetMessageId
  }, null, 2);
  const body = byId('message-body'); body.textContent = '';
  if (!m.body?.content) { body.textContent = '(Kein Body geliefert)'; return; }
  if (String(m.body.contentType).toLowerCase() === 'html') renderSanitizedHtml(body, m.body.content);
  else { const pre = document.createElement('pre'); pre.textContent = m.body.content; body.append(pre); }
}

function renderSanitizedHtml(container, html) {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  doc.querySelectorAll('script,style,iframe,object,embed,form,svg,math,link,meta').forEach((n) => n.remove());
  doc.querySelectorAll('*').forEach((el) => {
    for (const attr of [...el.attributes]) {
      if (/^on/i.test(attr.name) || ['src','srcset','href','action','formaction','poster','background'].includes(attr.name.toLowerCase())) el.removeAttribute(attr.name);
    }
  });
  const frame = document.createElement('iframe'); frame.className = 'mail-frame'; frame.setAttribute('sandbox', '');
  frame.srcdoc = `<!doctype html><meta charset="utf-8"><style>body{font-family:system-ui,sans-serif;overflow-wrap:anywhere}img{max-width:100%}</style>${doc.body.innerHTML}`;
  container.append(frame);
  const raw = document.createElement('details'); const summary = document.createElement('summary'); summary.textContent = 'Sanitisierte HTML-Quelle anzeigen';
  const pre = document.createElement('pre'); pre.textContent = doc.body.innerHTML; raw.append(summary, pre); container.append(raw);
}

function renderFolders(folders) { byId('folder-list').textContent = folders.map((f) => `${f.displayName} (${f.totalItemCount ?? '?'})`).join('\n') || 'Keine Ordner zurückgegeben.'; }
function renderLog(entries) { byId('runtime-log').textContent = formatLog(entries); byId('runtime-log').scrollTop = byId('runtime-log').scrollHeight; }
function formatLog(entries) { return entries.map((e) => `${new Date(e.timestamp).toLocaleTimeString()} [${e.level}] ${e.message}${e.data ? ` ${JSON.stringify(e.data)}` : ''}`).join('\n'); }
function setBusy(v) { document.querySelectorAll('button').forEach((b) => { if (!b.id.startsWith('btn-log')) b.disabled = v; }); }
function showTransientError(msg) { byId('last-error').textContent = msg; }
function byId(id) { return document.getElementById(id); }
function cell(text) { const td = document.createElement('td'); td.textContent = text; return td; }

function loadConfigUi() { const c = getIdentityConfig(); byId('config-client-id').value = c.clientId; byId('config-tenant-id').value = c.tenantId; byId('config-status').textContent = c.clientId ? 'Konfiguration vorhanden.' : 'Noch nicht konfiguriert.'; }
