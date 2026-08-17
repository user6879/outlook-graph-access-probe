const entries = [];
let sink = null;

export function setLogSink(fn) { sink = fn; }
export function clearLog() { entries.splice(0, entries.length); sink?.(entries); }
export function getLogEntries() { return entries.map((e) => ({ ...e })); }

export function log(level, message, data = undefined) {
  const entry = {
    timestamp: new Date().toISOString(),
    level,
    message,
    ...(data === undefined ? {} : { data: redact(data) })
  };
  entries.push(entry);
  sink?.(entries);
  return entry;
}

export const info = (message, data) => log('INFO', message, data);
export const warn = (message, data) => log('WARNING', message, data);
export const error = (message, data) => log('ERROR', message, data);
export const pass = (message, data) => log('PASS', message, data);
export const fail = (message, data) => log('FAIL', message, data);

function redact(value, key = '') {
  if (value == null) return value;
  const k = String(key).toLowerCase();
  if (/(access.?token|refresh.?token|authorization|cookie|secret|session.?token)/i.test(k)) return '[REDACTED]';
  if (typeof value === 'string') {
    if (/^Bearer\s+/i.test(value)) return '[REDACTED]';
    if (value.split('.').length === 3 && value.length > 100) return '[REDACTED_JWT]';
    return value.length > 4000 ? `${value.slice(0, 4000)}…[TRUNCATED]` : value;
  }
  if (Array.isArray(value)) return value.map((v) => redact(v));
  if (typeof value === 'object') {
    return Object.fromEntries(Object.entries(value).map(([kk, vv]) => [kk, redact(vv, kk)]));
  }
  return value;
}
