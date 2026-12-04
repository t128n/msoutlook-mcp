const BEARER_PATTERN = /\bBearer\s+[A-Za-z0-9\-._~+/]+=*/gi;
const JWT_PATTERN = /\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]*\b/g;
const COOKIE_HEADER_PATTERN = /\b(set-cookie|cookie)\s*:\s*[^\r\n]*/gi;
const EMAIL_PATTERN = /\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b/g;
const SENSITIVE_PARAM_PATTERN =
  /\b(access_token|refresh_token|id_token|client_secret|password|secret|api_key|apikey|token|authorization)=([^&\s"']+)/gi;
const TENANT_USER_GUID_PATH_PATTERN =
  /(login\.microsoftonline\.com\/|\/(?:tenants?|users?)\/)[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b/gi;

const SENSITIVE_KEYS = new Set([
  'authorization',
  'cookie',
  'setcookie',
  'token',
  'accesstoken',
  'refreshtoken',
  'idtoken',
  'secret',
  'clientsecret',
  'password',
  'apikey',
  'xanchormailbox',
  'email',
  'emailaddress',
  'from',
  'sender',
  'to',
  'cc',
  'bcc',
  'recipients',
  'torecipients',
  'ccrecipients',
  'bccrecipients',
  'subject',
  'body',
  'bodypreview',
  'tenantid',
  'userid',
]);

function normalizeKey(key: string): string {
  return key.toLowerCase().replace(/[-_]/g, '');
}

/**
 * Redacts secrets and PII (tokens, JWTs, cookies, email addresses, sensitive query params)
 * from free-form text before it leaves the process.
 */
export function redactString(input: string): string {
  return input
    .replace(BEARER_PATTERN, 'Bearer [REDACTED]')
    .replace(JWT_PATTERN, '[REDACTED_JWT]')
    .replace(COOKIE_HEADER_PATTERN, '$1: [REDACTED]')
    .replace(EMAIL_PATTERN, '[REDACTED_EMAIL]')
    .replace(SENSITIVE_PARAM_PATTERN, '$1=[REDACTED]')
    .replace(TENANT_USER_GUID_PATH_PATTERN, '$1[REDACTED_GUID]');
}

/**
 * Recursively redacts strings and sensitive fields in structured diagnostic details.
 */
export function redactValue<T>(value: T, seen: WeakSet<object> = new WeakSet()): T {
  if (typeof value === 'string') {
    return redactString(value) as unknown as T;
  }
  if (value === null || typeof value !== 'object') {
    return value;
  }
  if (seen.has(value)) {
    return '[Circular]' as unknown as T;
  }
  seen.add(value);

  if (Array.isArray(value)) {
    return value.map((item) => redactValue(item, seen)) as unknown as T;
  }

  if (value instanceof Error) {
    return {
      name: value.name,
      message: redactString(value.message),
      ...(value.stack ? { stack: redactString(value.stack) } : {}),
    } as unknown as T;
  }

  const out: Record<string, unknown> = {};
  for (const [key, entry] of Object.entries(value as Record<string, unknown>)) {
    if (SENSITIVE_KEYS.has(normalizeKey(key))) {
      out[key] = '[REDACTED]';
    } else {
      out[key] = redactValue(entry, seen);
    }
  }
  return out as T;
}
