import { describe, it, expect } from 'vitest';
import {
  extractGraphToken,
  extractOutlookServiceToken,
  extractSubstrateToken,
  hasGraphMailScopes,
  decodeJwtPayload,
} from './token-extractor.js';
import type { SessionState } from './session-store.js';

describe('token-extractor', () => {
  function makeJwt(aud: string, expOffsetSec: number, scp?: string) {
    const header = Buffer.from(JSON.stringify({ alg: 'none', typ: 'JWT' })).toString('base64url');
    const payload = Buffer.from(JSON.stringify({
      aud,
      exp: Math.floor(Date.now() / 1000) + expOffsetSec,
      name: 'Test User',
      ...(scp ? { scp } : {}),
    })).toString('base64url');
    return `${header}.${payload}.sig`;
  }

  it('decodes jwt payload correctly', () => {
    const jwt = makeJwt('https://graph.microsoft.com', 3600);
    const decoded = decodeJwtPayload(jwt);
    expect(decoded?.aud).toBe('https://graph.microsoft.com');
    expect(decoded?.name).toBe('Test User');
  });

  it('extracts graph token when audience matches', () => {
    const validGraphJwt = makeJwt('https://graph.microsoft.com', 3600);
    const state: SessionState = {
      cookies: [],
      origins: [
        {
          origin: 'https://outlook.cloud.microsoft',
          localStorage: [
            {
              name: 'item1',
              value: JSON.stringify({
                credentialType: 'AccessToken',
                target: 'mail.read',
                secret: validGraphJwt,
              }),
            },
          ],
        },
      ],
    };

    const tokenInfo = extractGraphToken(state);
    expect(tokenInfo).not.toBeNull();
    expect(tokenInfo?.token).toBe(validGraphJwt);
  });

  it('extracts substrate token when target matches substratesearch', () => {
    const substrateJwt = makeJwt('https://substrate.office.com', 3600);
    const state: SessionState = {
      cookies: [],
      origins: [
        {
          origin: 'https://outlook.cloud.microsoft',
          localStorage: [
            {
              name: 'item2',
              value: JSON.stringify({
                credentialType: 'AccessToken',
                target: 'https://substrate.office.com/substratesearch-internal.readwrite',
                secret: substrateJwt,
              }),
            },
          ],
        },
      ],
    };

    const tokenInfo = extractSubstrateToken(state);
    expect(tokenInfo).not.toBeNull();
    expect(tokenInfo?.token).toBe(substrateJwt);
  });

  it('extracts outlook service token and ignores graph tokens even with mail scopes', () => {
    const graphJwt = makeJwt('https://graph.microsoft.com', 3600, 'Mail.ReadWrite User.Read');
    const outlookJwt = makeJwt('https://outlook.office.com/', 3600, 'Mail.ReadWrite Calendars.ReadWrite');
    const state: SessionState = {
      cookies: [],
      origins: [
        {
          origin: 'https://outlook.cloud.microsoft',
          localStorage: [
            {
              name: 'graph',
              value: JSON.stringify({
                credentialType: 'AccessToken',
                target: 'https://graph.microsoft.com/Mail.ReadWrite',
                secret: graphJwt,
              }),
            },
            {
              name: 'outlook',
              value: JSON.stringify({
                credentialType: 'AccessToken',
                target: 'https://outlook.office.com/Mail.ReadWrite',
                secret: outlookJwt,
              }),
            },
          ],
        },
      ],
    };

    expect(extractOutlookServiceToken(state)?.token).toBe(outlookJwt);
    expect(hasGraphMailScopes(graphJwt)).toBe(true);
    expect(hasGraphMailScopes(makeJwt('https://graph.microsoft.com', 3600, 'Chat.Read User.Read'))).toBe(false);
  });
});
