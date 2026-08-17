import { APP_CONFIG } from './config.js';
import { info, pass, fail, warn } from './logger.js';

const state = {
  app: { name: APP_CONFIG.appName, version: APP_CONFIG.version },
  timestamp: null,
  environment: {},
  identity: { login: {}, token: {} },
  graph: { me: {}, messages: {}, pagination: {}, selectedMessage: {}, mailFolders: {}, requests: [] },
  errors: [],
  finalAssessment: { status: 'NOT_TESTED', reason: 'Test noch nicht abgeschlossen.', requiredAdministrativeAction: null }
};

export function getState() { return state; }
export function addError(err) { state.errors.push({ timestamp: new Date().toISOString(), ...err }); }
export function recordGraphRequest(record) { state.graph.requests.push(record); }

export function checkEnvironment(officeInfo = {}) {
  const officeAvailable = typeof Office !== 'undefined' && !!Office.context;
  const mailbox = !!Office?.context?.mailbox;
  let naa = false;
  try { naa = !!Office?.context?.requirements?.isSetSupported?.('NestedAppAuth', '1.1'); } catch { naa = false; }
  const platform = officeInfo.platform || Office?.context?.platform || 'unknown';
  const host = officeInfo.host || 'unknown';
  const diag = Office?.context?.diagnostics || {};

  state.timestamp = new Date().toISOString();
  state.environment = {
    officeJs: { status: officeAvailable ? 'PASS' : 'FAIL', initialized: officeAvailable },
    outlook: {
      status: mailbox ? 'PASS' : 'FAIL',
      host,
      platform,
      hostVersion: diag.version || null,
      mailboxContext: mailbox,
      requirementMailbox13: !!Office?.context?.requirements?.isSetSupported?.('Mailbox', '1.3')
    },
    naa: { status: naa ? 'PASS' : 'FAIL', supported: naa, requirementSet: 'NestedAppAuth 1.1' },
    msal: { status: 'NOT_TESTED', available: null }
  };

  officeAvailable ? pass('Office.js initialized') : fail('Office.js unavailable');
  mailbox ? pass('Outlook mailbox context available', { host, platform, version: diag.version }) : fail('Outlook mailbox context unavailable');
  naa ? pass('Nested App Authentication supported') : warn('Nested App Authentication not supported in this host');
  return state.environment;
}

export function markMsal(ok, detail = null) {
  state.environment.msal = { status: ok ? 'PASS' : 'FAIL', available: ok, detail };
  ok ? pass('MSAL NAA initialized') : fail('MSAL NAA initialization failed', detail);
}

export function safeTokenMetadata(accessToken, account, expiresOn) {
  const claims = decodeJwtPayload(accessToken);
  const scopes = String(claims?.scp || '').split(' ').filter(Boolean);
  return {
    acquired: true,
    tokenType: 'Bearer',
    expiresAt: expiresOn instanceof Date ? expiresOn.toISOString() : (expiresOn || null),
    tenantId: claims?.tid || account?.tenantId || null,
    userObjectId: claims?.oid || account?.localAccountId || null,
    username: account?.username || claims?.preferred_username || null,
    scopes
  };
}

function decodeJwtPayload(token) {
  try {
    const part = token.split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
    const padded = part.padEnd(Math.ceil(part.length / 4) * 4, '=');
    return JSON.parse(decodeURIComponent(Array.from(atob(padded)).map((c) => `%${c.charCodeAt(0).toString(16).padStart(2, '0')}`).join('')));
  } catch { return {}; }
}

export function assess() {
  const naa = state.environment?.naa?.supported === true;
  const login = state.identity?.login?.status === 'PASS';
  const mailScope = state.identity?.token?.mailReadPresent === true;
  const messages = state.graph?.messages?.status === 'PASS';
  const body = state.graph?.selectedMessage?.bodyReadable === true;
  const pagination = state.graph?.pagination?.status === 'PASS';

  if (naa && login && mailScope && messages && body && pagination) {
    state.finalAssessment = { status: 'GO', reason: 'Eigene Entra-App und Outlook-Add-in konnten delegiertes Mail.Read nutzen, Nachrichten lesen, einen Body abrufen und paginieren.', requiredAdministrativeAction: null };
    return state.finalAssessment;
  }

  const lastCategories = state.errors.map((e) => e.category).filter(Boolean);
  if (lastCategories.includes('ADMIN_CONSENT_REQUIRED') || lastCategories.includes('USER_CONSENT_BLOCKED')) {
    state.finalAssessment = { status: 'CONDITIONAL_GO', reason: 'Der Identitätspfad ist grundsätzlich erreichbar, Mail.Read benötigt jedoch administrative Freigabe.', requiredAdministrativeAction: 'Administrator muss die erforderliche delegierte Microsoft-Graph-Berechtigung Mail.Read für diese App genehmigen bzw. User-Consent erlauben.' };
  } else if (!naa) {
    state.finalAssessment = { status: 'CONDITIONAL_GO', reason: 'Nested App Authentication 1.1 wird in dieser Outlook-Umgebung nicht unterstützt; der Kernpfad kann hier nicht abschließend getestet werden.', requiredAdministrativeAction: 'Test in einer NAA-unterstützten aktuellen Outlook-Web- oder New-Outlook-Umgebung wiederholen. Dies ist noch kein Tenant-No-Go.' };
  } else if (lastCategories.includes('CONDITIONAL_ACCESS_BLOCKED')) {
    state.finalAssessment = { status: 'CONDITIONAL_GO', reason: 'Conditional Access blockiert den aktuellen Authentifizierungsversuch. Ob dies ein endgültiges No-Go ist, muss administrativ geklärt werden.', requiredAdministrativeAction: 'Conditional-Access-Richtlinie durch den Microsoft-365-/Entra-Administrator prüfen und Freigabepfad bewerten.' };
  } else {
    state.finalAssessment = { status: 'NOT_TESTED', reason: 'Mindestens ein obligatorischer Gate-Test fehlt oder ist fehlgeschlagen. Ein echtes NO_GO darf ohne nachgewiesene, nicht behebbaren Tenant-Sperre nicht automatisch angenommen werden.', requiredAdministrativeAction: null };
  }
  return state.finalAssessment;
}

export function makeExport(logEntries) {
  assess();
  return JSON.parse(JSON.stringify({
    ...state,
    timestamp: new Date().toISOString(),
    runtimeLog: logEntries,
    privacy: {
      accessTokensIncluded: false,
      refreshTokensIncluded: false,
      mailBodiesIncluded: false,
      clientSecretsIncluded: false
    }
  }));
}
