function textOf(error) {
  return [error?.errorCode, error?.code, error?.name, error?.message, error?.errorMessage, error?.subError]
    .filter(Boolean).join(' | ');
}

export function extractAadsts(error) {
  const text = textOf(error);
  const match = text.match(/AADSTS\d+/i);
  return match ? match[0].toUpperCase() : null;
}

export function classifyIdentityError(error) {
  const text = textOf(error).toLowerCase();
  const aadsts = extractAadsts(error);
  let category = 'TOKEN_ACQUISITION_FAILED';

  if (text.includes('user_cancelled') || text.includes('user canceled') || text.includes('user cancelled')) category = 'USER_DECLINED';
  else if (aadsts === 'AADSTS65004' || text.includes('consent declined')) category = 'USER_DECLINED';
  else if (aadsts === 'AADSTS90094' || text.includes('admin consent')) category = 'ADMIN_CONSENT_REQUIRED';
  else if (aadsts === 'AADSTS53003' || text.includes('conditional access') || text.includes('blocked by conditional access')) category = 'CONDITIONAL_ACCESS_BLOCKED';
  else if (aadsts === 'AADSTS50076' || text.includes('multi-factor') || text.includes('mfa')) category = 'CONSENT_REQUIRED';
  else if (aadsts === 'AADSTS65001' || text.includes('consent_required') || text.includes('interaction_required')) category = 'CONSENT_REQUIRED';
  else if (text.includes('access_denied') && text.includes('consent')) category = 'USER_CONSENT_BLOCKED';
  else if (text.includes('client id') || text.includes('application') && text.includes('not found')) category = 'LOGIN_FAILED';

  return {
    category,
    aadsts,
    error: error?.name || error?.code || error?.errorCode || 'IdentityError',
    errorDescription: error?.message || error?.errorMessage || String(error),
    correlationId: error?.correlationId || null,
    traceId: error?.traceId || null,
    timestamp: error?.timestamp || new Date().toISOString()
  };
}

export function classifyGraphError(status, graphBody = {}, networkError = null) {
  if (networkError) return 'GRAPH_NETWORK_ERROR';
  if (status === 401) return 'GRAPH_UNAUTHORIZED';
  if (status === 403) return 'GRAPH_FORBIDDEN';
  if (status === 429) return 'GRAPH_THROTTLED';
  const code = graphBody?.error?.code?.toLowerCase?.() || '';
  if (code.includes('mailbox') || code.includes('erroraccessdenied')) return 'GRAPH_MAILBOX_ACCESS_FAILED';
  return 'GRAPH_UNKNOWN_ERROR';
}
