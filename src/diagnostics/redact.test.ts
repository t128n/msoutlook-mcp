import { describe, expect, it } from 'vitest';
import { redactString, redactValue } from './redact.js';

describe('redactString', () => {
  it('redacts Bearer tokens and standalone JWTs', () => {
    const jwt =
      'eyJhbGciOiJSUzI1NiIsInR5cCI6IkpXVCJ9.eyJzdWIiOiIxMjM0NTY3ODkwIn0.SflKxwRJSMeKKF2QT4fwpMeJf36POk6yJV_adQssw5c';
    const input = `Authorization: Bearer ${jwt} failed; raw=${jwt}`;

    const result = redactString(input);

    expect(result).not.toContain('eyJhbGci');
    expect(result).not.toContain('SflKxwRJSMeKKF2QT4fwpMeJf36POk6yJV_adQssw5c');
    expect(result).toContain('Bearer [REDACTED]');
    expect(result).toContain('[REDACTED_JWT]');
  });

  it('redacts Cookie/Set-Cookie headers, email addresses, and sensitive params', () => {
    const input = [
      'Cookie: ESTSAUTH=secret-cookie-123; rtFa=abc',
      'set-cookie: FedAuth=xyz; Path=/; HttpOnly',
      'Failed for alice.smith@contoso.com and bob+tag@example.co.uk',
      'https://login.microsoftonline.com/common/oauth2/v2.0/token?access_token=tok123&refresh_token=ref456&client_secret=sec789',
      'X-AnchorMailbox: alice.smith@contoso.com',
    ].join('\n');

    const result = redactString(input);

    expect(result).not.toContain('secret-cookie-123');
    expect(result).not.toContain('FedAuth=xyz');
    expect(result).not.toContain('alice.smith@contoso.com');
    expect(result).not.toContain('bob+tag@example.co.uk');
    expect(result).not.toContain('tok123');
    expect(result).not.toContain('ref456');
    expect(result).not.toContain('sec789');
    expect(result).toContain('Cookie: [REDACTED]');
    expect(result).toContain('set-cookie: [REDACTED]');
    expect(result).toContain('[REDACTED_EMAIL]');
  });

  it('redacts tenant and user GUIDs in Microsoft auth and API URL paths', () => {
    const tenantGuid = '12345678-90ab-cdef-1234-567890abcdef';
    const userGuid = 'ABCDEF12-3456-7890-ABCD-EF1234567890';
    const tenantGuid2 = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee';
    const input = [
      `https://login.microsoftonline.com/${tenantGuid}/oauth2/v2.0/token`,
      `https://graph.microsoft.com/v1.0/users/${userGuid}/messages`,
      `https://api.example.com/tenants/${tenantGuid2}/config`,
      'https://login.microsoftonline.com/common/oauth2/v2.0/authorize',
    ].join('\n');

    const result = redactString(input);

    expect(result).not.toContain(tenantGuid);
    expect(result).not.toContain(userGuid);
    expect(result).not.toContain(tenantGuid2);
    expect(result).toContain('https://login.microsoftonline.com/[REDACTED_GUID]/oauth2/v2.0/token');
    expect(result).toContain('https://graph.microsoft.com/v1.0/users/[REDACTED_GUID]/messages');
    expect(result).toContain('https://api.example.com/tenants/[REDACTED_GUID]/config');
    expect(result).toContain('https://login.microsoftonline.com/common/oauth2/v2.0/authorize');
  });
});

describe('redactValue', () => {
  it('recursively redacts sensitive object keys, nested strings, and circular refs', () => {
    const payload: Record<string, unknown> = {
      status: 500,
      headers: {
        Authorization: 'Bearer super-secret-token',
        'Set-Cookie': 'ESTSAUTH=abc',
        'X-AnchorMailbox': 'user@contoso.com',
        'Content-Type': 'application/json',
      },
      message: {
        subject: 'Confidential Q4 Merger',
        bodyPreview: 'Private details here',
        from: 'ceo@contoso.com',
      },
      details: ['Failed for bob@contoso.com'],
    };
    payload.self = payload;

    const redacted = redactValue(payload) as Record<string, unknown>;

    expect(redacted.status).toBe(500);
    expect((redacted.headers as Record<string, unknown>).Authorization).toBe('[REDACTED]');
    expect((redacted.headers as Record<string, unknown>)['Set-Cookie']).toBe('[REDACTED]');
    expect((redacted.headers as Record<string, unknown>)['X-AnchorMailbox']).toBe('[REDACTED]');
    expect((redacted.headers as Record<string, unknown>)['Content-Type']).toBe('application/json');
    expect((redacted.message as Record<string, unknown>).subject).toBe('[REDACTED]');
    expect((redacted.message as Record<string, unknown>).bodyPreview).toBe('[REDACTED]');
    expect((redacted.message as Record<string, unknown>).from).toBe('[REDACTED]');
    expect((redacted.details as string[])[0]).toBe('Failed for [REDACTED_EMAIL]');
    expect(redacted.self).toBe('[Circular]');
  });
});
