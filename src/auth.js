import { createNestablePublicClientApplication } from 'https://cdn.jsdelivr.net/npm/@azure/msal-browser@5.4.0/+esm';
import { APP_CONFIG, getIdentityConfig, getAuthority, assertConfigured } from './config.js';
import { markMsal, getState, addError, safeTokenMetadata } from './diagnostics.js';
import { classifyIdentityError } from './error-classifier.js';
import { info, pass, fail, warn } from './logger.js';

let msalInstance = null;
let activeAccount = null;
let latestToken = null;

export async function initializeAuth() {
  assertConfigured();
  if (msalInstance) return msalInstance;
  try {
    msalInstance = await createNestablePublicClientApplication({
      auth: { clientId: getIdentityConfig().clientId, authority: getAuthority() },
      cache: { cacheLocation: 'localStorage' }
    });
    markMsal(true);
    return msalInstance;
  } catch (err) {
    const classified = classifyIdentityError(err);
    classified.category = 'MSAL_INITIALIZATION_FAILED';
    addError(classified);
    markMsal(false, classified);
    throw err;
  }
}

async function acquire(scopes, purpose) {
  await initializeAuth();
  info(`Token request started: ${purpose}`, { scopes });
  const silentRequest = { scopes, ...(activeAccount ? { account: activeAccount } : {}) };
  try {
    const result = await msalInstance.acquireTokenSilent(silentRequest);
    activeAccount = result.account || activeAccount;
    latestToken = result.accessToken;
    pass(`Token acquired silently: ${purpose}`, { scopes: result.scopes, expiresOn: result.expiresOn });
    return result;
  } catch (silentError) {
    warn(`Silent token acquisition requires interaction: ${purpose}`, { error: silentError?.name, code: silentError?.errorCode });
    try {
      const result = await msalInstance.acquireTokenPopup({ scopes, ...(activeAccount ? { account: activeAccount } : {}) });
      activeAccount = result.account || activeAccount;
      latestToken = result.accessToken;
      pass(`Interactive token acquisition successful: ${purpose}`, { scopes: result.scopes, expiresOn: result.expiresOn });
      return result;
    } catch (popupError) {
      const classified = classifyIdentityError(popupError);
      addError(classified);
      fail(`Token acquisition failed: ${purpose}`, classified);
      throw Object.assign(popupError, { classified });
    }
  }
}

export async function loginIdentity() {
  const result = await acquire(APP_CONFIG.scopes.identity, 'User.Read');
  const tokenMeta = safeTokenMetadata(result.accessToken, result.account, result.expiresOn);
  const state = getState();
  state.identity.login = { status: 'PASS', account: { username: result.account?.username || null, name: result.account?.name || null, homeAccountId: truncate(result.account?.homeAccountId) } };
  state.identity.token.userRead = tokenMeta;
  state.identity.token.userReadPresent = tokenMeta.scopes.some((s) => s.toLowerCase() === 'user.read');
  return result.accessToken;
}

export async function acquireMailRead() {
  const result = await acquire(APP_CONFIG.scopes.mailRead, 'Mail.Read');
  const tokenMeta = safeTokenMetadata(result.accessToken, result.account, result.expiresOn);
  const state = getState();
  state.identity.token.mailRead = tokenMeta;
  state.identity.token.mailReadPresent = tokenMeta.scopes.some((s) => s.toLowerCase() === 'mail.read');
  if (!state.identity.token.mailReadPresent) {
    const err = { category: 'MAIL_READ_SCOPE_MISSING', error: 'ScopeMissing', errorDescription: 'Access token contains no Mail.Read scope.', timestamp: new Date().toISOString() };
    addError(err); fail('Mail.Read scope missing in token', err); throw Object.assign(new Error(err.errorDescription), { classified: err });
  }
  pass('Mail.Read scope present in token', { scopes: tokenMeta.scopes });
  return result.accessToken;
}

export function getLatestAccessToken() { return latestToken; }
function truncate(v) { return v ? `${v.slice(0, 10)}…` : null; }

export function resetAuth() { msalInstance = null; activeAccount = null; latestToken = null; }
