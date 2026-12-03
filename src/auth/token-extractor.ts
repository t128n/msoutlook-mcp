/**
 * Token extraction from session state.
 */

import {
  readSessionState,
  writeSessionState,
  readTokenCache,
  writeTokenCache,
  getOutlookOrigin,
  type SessionState,
} from './session-store.js';

export interface TokenInfo {
  token: string;
  expiry: Date;
}

export function decodeJwtPayload(token: string): Record<string, unknown> | null {
  try {
    const parts = token.split('.');
    if (parts.length < 2 || !parts[1]) return null;
    const base64 = parts[1].replace(/-/g, '+').replace(/_/g, '/');
    const json = Buffer.from(base64, 'base64').toString('utf8');
    return JSON.parse(json) as Record<string, unknown>;
  } catch {
    return null;
  }
}

function isJwtToken(value: unknown): value is string {
  return typeof value === 'string' && value.startsWith('ey');
}

type LocalStorageEntry = { name: string; value: string };

function outlookLocalStorage(state?: SessionState): LocalStorageEntry[] {
  const sessionState = state ?? readSessionState();
  if (!sessionState) return [];
  
  const entries: LocalStorageEntry[] = [];
  const primaryOrigin = getOutlookOrigin(sessionState);
  for (const orig of sessionState.origins) {
    if (orig.origin === primaryOrigin || orig.origin.includes('outlook') || orig.origin.includes('teams')) {
      entries.push(...orig.localStorage);
    }
  }
  return entries;
}

function bestJwt(
  state: SessionState | undefined,
  match: (entry: { credentialType?: string; target?: string; realm?: string }, payload: Record<string, unknown>) => boolean,
): TokenInfo | null {
  let best: TokenInfo | null = null;
  for (const item of outlookLocalStorage(state)) {
    try {
      const entry = JSON.parse(item.value);
      if (!isJwtToken(entry.secret)) continue;
      const payload = decodeJwtPayload(entry.secret);
      if (!payload || typeof payload.exp !== 'number' || !match(entry, payload)) continue;
      const expiry = new Date(payload.exp * 1000);
      if (expiry.getTime() <= Date.now()) continue;
      if (!best || expiry > best.expiry) best = { token: entry.secret, expiry };
    } catch {
      continue;
    }
  }
  return best;
}

export const GRAPH_AUDIENCES = ['https://graph.microsoft.com', '00000003-0000-0000-c000-000000000000'];

export function extractGraphToken(state?: SessionState): TokenInfo | null {
  return bestJwt(state, (entry, payload) =>
    (entry.credentialType === 'AccessToken' || !entry.credentialType) &&
    GRAPH_AUDIENCES.includes(String(payload.aud)));
}

export function extractSubstrateToken(state?: SessionState): TokenInfo | null {
  return bestJwt(state, (entry, payload) => {
    const target = (entry.target || '').toLowerCase();
    const aud = String(payload.aud || '').toLowerCase();
    return target.includes('substratesearch') || aud.includes('substrate.office.com');
  });
}

export function hasGraphMailScopes(token: string): boolean {
  const payload = decodeJwtPayload(token);
  const scp = String(payload?.scp || '').toLowerCase();
  return scp.includes('mail.') || scp.includes('calendars.');
}

export function extractOutlookServiceToken(state?: SessionState): TokenInfo | null {
  return bestJwt(state, (entry, payload) => {
    if (entry.credentialType && entry.credentialType !== 'AccessToken') return false;
    if (GRAPH_AUDIENCES.includes(String(payload.aud))) return false;
    const target = (entry.target || '').toLowerCase();
    const aud = String(payload.aud || '').toLowerCase();
    const scp = String(payload.scp || '').toLowerCase();
    return target.includes('mail.readwrite') || scp.includes('mail.readwrite') || aud.includes('outlook.office.com');
  });
}

export function getValidOutlookServiceToken(): string | null {
  const extracted = extractOutlookServiceToken();
  return extracted ? extracted.token : null;
}

export function getValidGraphToken(): string | null {
  const cache = readTokenCache();
  if (cache?.graphToken && cache.graphTokenExpiry && cache.graphTokenExpiry > Date.now()) {
    return cache.graphToken;
  }

  const extracted = extractGraphToken();
  if (!extracted) return null;

  writeTokenCache({
    ...cache,
    graphToken: extracted.token,
    graphTokenExpiry: extracted.expiry.getTime(),
    extractedAt: Date.now(),
  });
  return extracted.token;
}

export function getValidSubstrateToken(): string | null {
  const cache = readTokenCache();
  if (cache?.substrateToken && cache.substrateTokenExpiry && cache.substrateTokenExpiry > Date.now()) {
    return cache.substrateToken;
  }

  const extracted = extractSubstrateToken();
  if (!extracted) return null;

  writeTokenCache({
    ...cache,
    substrateToken: extracted.token,
    substrateTokenExpiry: extracted.expiry.getTime(),
    extractedAt: Date.now(),
  });
  return extracted.token;
}

export function extractCanary(state?: SessionState): string | null {
  const sessionState = state ?? readSessionState();
  if (!sessionState) return null;
  const cookie = sessionState.cookies.find(c => c.name === 'X-OWA-CANARY');
  return cookie?.value ?? null;
}
