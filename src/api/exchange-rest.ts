export function isExchangeRestBaseUrl(baseUrl: string): boolean {
  return baseUrl.includes('outlook.office.com');
}

const CONTENT_TYPE_MAP: Record<string, string> = {
  text: 'Text',
  html: 'HTML',
};

const ATTENDEE_TYPE_MAP: Record<string, string> = {
  required: 'Required',
  optional: 'Optional',
  resource: 'Resource',
};

const FLAG_STATUS_MAP: Record<string, string> = {
  flagged: 'Flagged',
  complete: 'Complete',
  notflagged: 'NotFlagged',
};

const ODATA_TYPE_MAP: Record<string, string> = {
  '#microsoft.graph.fileAttachment': '#Microsoft.OutlookServices.FileAttachment',
};

function toPascalKey(key: string): string {
  if (!key || key.startsWith('@')) return key;
  return key[0]!.toUpperCase() + key.slice(1);
}

export function toExchangeRestPayload(value: unknown, parentKey?: string): unknown {
  if (Array.isArray(value)) {
    return value.map((item) => toExchangeRestPayload(item, parentKey));
  }
  if (!value || typeof value !== 'object') {
    return value;
  }

  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
    if (v === undefined) continue;
    const pascalKey = toPascalKey(k);
    if (k === '@odata.type' && typeof v === 'string') {
      out[k] = ODATA_TYPE_MAP[v] ?? v;
    } else if (pascalKey === 'ContentType' && typeof v === 'string') {
      out[pascalKey] = CONTENT_TYPE_MAP[v.toLowerCase()] ?? v;
    } else if (pascalKey === 'Type' && parentKey === 'Attendees' && typeof v === 'string') {
      out[pascalKey] = ATTENDEE_TYPE_MAP[v.toLowerCase()] ?? v;
    } else if (pascalKey === 'FlagStatus' && typeof v === 'string') {
      out[pascalKey] = FLAG_STATUS_MAP[v.toLowerCase()] ?? v;
    } else {
      out[pascalKey] = toExchangeRestPayload(v, pascalKey);
    }
  }
  return out;
}
