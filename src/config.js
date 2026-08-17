const STORAGE_KEY = 'outlookGraphAccessProbe.config.v1';

export const APP_CONFIG = Object.freeze({
  appName: 'Outlook Graph Access Probe',
  version: '1.0.1-rc-phase1-zero-install',
  graphBaseUrl: 'https://graph.microsoft.com/v1.0',
  scopes: Object.freeze({
    identity: ['User.Read'],
    mailRead: ['Mail.Read']
  })
});

export function getIdentityConfig() {
  try {
    const saved = JSON.parse(localStorage.getItem(STORAGE_KEY) || '{}');
    return {
      clientId: String(saved.clientId || '').trim(),
      tenantId: String(saved.tenantId || '').trim() || 'common'
    };
  } catch {
    return { clientId: '', tenantId: 'common' };
  }
}

export function saveIdentityConfig(clientId, tenantId) {
  const normalized = {
    clientId: String(clientId || '').trim(),
    tenantId: String(tenantId || '').trim() || 'common'
  };
  localStorage.setItem(STORAGE_KEY, JSON.stringify(normalized));
  return normalized;
}

export function getAuthority() {
  const { tenantId } = getIdentityConfig();
  return `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}`;
}

export function assertConfigured() {
  const { clientId } = getIdentityConfig();
  if (!clientId) {
    throw Object.assign(new Error('Application/Client ID fehlt. Bitte zuerst unter „Entra-Konfiguration“ speichern.'), {
      code: 'CONFIG_CLIENT_ID_MISSING'
    });
  }
}
