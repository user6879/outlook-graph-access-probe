import { APP_CONFIG } from './config.js';
import { recordGraphRequest, getState, addError } from './diagnostics.js';
import { classifyGraphError } from './error-classifier.js';
import { info, pass, fail, warn } from './logger.js';

export async function graphGet(token, endpointOrUrl, options = {}) {
  const url = endpointOrUrl.startsWith('https://') ? endpointOrUrl : `${APP_CONFIG.graphBaseUrl}${endpointOrUrl}`;
  const clientRequestId = crypto.randomUUID();
  const start = performance.now();
  info('Graph GET', { endpoint: safeEndpoint(url), clientRequestId });
  try {
    const response = await fetch(url, {
      method: 'GET',
      headers: {
        Authorization: `Bearer ${token}`,
        Accept: 'application/json',
        'client-request-id': clientRequestId,
        'return-client-request-id': 'true',
        ...(options.preferBodyType ? { Prefer: `outlook.body-content-type="${options.preferBodyType}"` } : {})
      }
    });
    const durationMs = Math.round(performance.now() - start);
    let body = null;
    try { body = await response.json(); } catch { body = null; }
    const record = {
      method: 'GET', endpoint: safeEndpoint(url), httpStatus: response.status, requestDurationMs: durationMs,
      requestId: response.headers.get('request-id'), clientRequestId,
      date: response.headers.get('date'), retryAfter: response.headers.get('retry-after'),
      graphErrorCode: body?.error?.code || null, graphErrorMessage: body?.error?.message || null
    };
    recordGraphRequest(record);
    if (!response.ok) {
      const category = classifyGraphError(response.status, body);
      const err = { category, ...record };
      addError(err); fail(`Graph request failed: HTTP ${response.status}`, err);
      throw Object.assign(new Error(body?.error?.message || `Graph HTTP ${response.status}`), { status: response.status, graph: body, classified: err });
    }
    pass(`Graph request successful: HTTP ${response.status}`, { endpoint: record.endpoint, durationMs, requestId: record.requestId });
    return { data: body, response, record };
  } catch (err) {
    if (err?.classified) throw err;
    const durationMs = Math.round(performance.now() - start);
    const category = classifyGraphError(0, {}, err);
    const classified = { category, method: 'GET', endpoint: safeEndpoint(url), requestDurationMs: durationMs, error: err?.name || 'NetworkError', errorDescription: err?.message || String(err), timestamp: new Date().toISOString() };
    addError(classified); fail('Graph network error', classified);
    throw Object.assign(err, { classified });
  }
}

export async function getMe(token) {
  const { data } = await graphGet(token, '/me?$select=id,displayName,userPrincipalName,mail');
  const state = getState();
  state.graph.me = { status: 'PASS', id: truncate(data.id), displayName: data.displayName || null, userPrincipalName: redactUser(data.userPrincipalName), mail: redactUser(data.mail) };
  return data;
}

export async function getMessages(token) {
  const select = 'id,subject,from,sender,receivedDateTime,isRead,hasAttachments,bodyPreview';
  const { data } = await graphGet(token, `/me/messages?$top=10&$select=${encodeURIComponent(select)}`);
  const messages = Array.isArray(data?.value) ? data.value : [];
  const state = getState();
  state.graph.messages = { status: 'PASS', count: messages.length, hasNextLink: !!data?.['@odata.nextLink'], nextLinkPresent: !!data?.['@odata.nextLink'] };
  state.graph._nextLink = data?.['@odata.nextLink'] || null;
  state.graph._messages = messages;
  return { messages, nextLink: data?.['@odata.nextLink'] || null };
}

export async function getMessageDetail(token, messageId) {
  const select = 'id,subject,from,sender,toRecipients,ccRecipients,receivedDateTime,sentDateTime,isRead,hasAttachments,bodyPreview,body,internetMessageId';
  const { data } = await graphGet(token, `/me/messages/${encodeURIComponent(messageId)}?$select=${encodeURIComponent(select)}`, { preferBodyType: 'html' });
  const state = getState();
  state.graph.selectedMessage = {
    status: 'PASS', id: hashish(data.id), subject: '[REDACTED]', bodyReadable: !!data?.body && typeof data.body.content === 'string',
    bodyContentType: data?.body?.contentType || null, hasAttachments: !!data?.hasAttachments, internetMessageIdPresent: !!data?.internetMessageId
  };
  return data;
}

export async function testPagination(token) {
  const state = getState();
  const nextLink = state.graph._nextLink;
  if (!nextLink) {
    state.graph.pagination = { status: 'FAIL', page1: 'PASS', page2: 'NOT_TESTED', reason: 'Keine @odata.nextLink vorhanden; Postfach enthält möglicherweise zu wenige Nachrichten.' };
    warn('Pagination cannot be demonstrated because @odata.nextLink is absent');
    return { status: 'NO_NEXT_LINK', messages: [] };
  }
  const { data } = await graphGet(token, nextLink);
  const messages = Array.isArray(data?.value) ? data.value : [];
  state.graph.pagination = { status: 'PASS', page1: 'PASS', page2: 'PASS', page2Count: messages.length };
  pass('Pagination page 2 successful', { count: messages.length });
  return { status: 'PASS', messages };
}

export async function getMailFolders(token) {
  const { data } = await graphGet(token, '/me/mailFolders?$top=100&$select=id,displayName,totalItemCount,unreadItemCount');
  const folders = Array.isArray(data?.value) ? data.value : [];
  getState().graph.mailFolders = { status: 'PASS', count: folders.length, displayNames: folders.map((f) => f.displayName).slice(0, 100) };
  return folders;
}

function safeEndpoint(url) { try { const u = new URL(url); return `${u.origin}${u.pathname}${u.search}`; } catch { return url; } }
function truncate(v) { return v ? `${String(v).slice(0, 10)}…` : null; }
function redactUser(v) { if (!v || !String(v).includes('@')) return v || null; const [a, b] = String(v).split('@'); return `${a.slice(0, 2)}***@${b}`; }
function hashish(v) { if (!v) return null; let h = 2166136261; for (const c of String(v)) h = Math.imul(h ^ c.charCodeAt(0), 16777619); return `fnv32:${(h >>> 0).toString(16)}`; }
