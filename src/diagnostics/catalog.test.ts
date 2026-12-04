import { describe, expect, it } from 'vitest';
import { Diagnostic } from 'nostics';
import { ErrorCode } from '../types/errors.js';
import {
  DIAGNOSTIC_CODES,
  createDiagnostic,
  diagnostics,
  getDiagnosticMetadata,
} from './catalog.js';

describe('diagnostic catalog', () => {
  it('defines a nostics diagnostic for every ErrorCode with docsBase, why, fix, retryable, and reportable', () => {
    const allCodes = Object.values(ErrorCode);
    expect(DIAGNOSTIC_CODES).toEqual(expect.arrayContaining(allCodes));
    expect(DIAGNOSTIC_CODES).toHaveLength(allCodes.length);

    for (const code of allCodes) {
      const diag = createDiagnostic(code);
      expect(diag).toBeInstanceOf(Diagnostic);
      expect(diagnostics.is(diag)).toBe(true);
      expect(diagnostics[code].is(diag)).toBe(true);
      expect(diag.code).toBe(code);
      expect(diag.docs).toBe(
        `https://t128n.github.io/msoutlook-mcp/reference/errors/#${code.toLowerCase()}`
      );
      expect(diag.why.length).toBeGreaterThan(0);
      expect(diag.fix?.length).toBeGreaterThan(0);
      expect(typeof diag.data.retryable).toBe('boolean');
      expect(typeof diag.data.reportable).toBe('boolean');

      const meta = getDiagnosticMetadata(code);
      expect(meta.docsUrl).toBe(diag.docs);
      expect(meta.retryable).toBe(diag.data.retryable);
      expect(meta.reportable).toBe(diag.data.reportable);
    }
  });

  it('marks expected user/environment errors non-reportable and upstream/unexpected errors reportable', () => {
    const nonReportable = [
      ErrorCode.AUTH_REQUIRED,
      ErrorCode.AUTH_EXPIRED,
      ErrorCode.ACCESS_DENIED,
      ErrorCode.RATE_LIMITED,
      ErrorCode.NOT_FOUND,
      ErrorCode.INVALID_INPUT,
      ErrorCode.TIMEOUT,
      ErrorCode.GUARDRAIL_BLOCKED,
    ];
    const reportable = [
      ErrorCode.API_ERROR,
      ErrorCode.API_SCHEMA_CHANGED,
      ErrorCode.BROWSER_ERROR,
      ErrorCode.NETWORK_ERROR,
      ErrorCode.UNKNOWN,
    ];

    for (const code of nonReportable) {
      expect(getDiagnosticMetadata(code).reportable).toBe(false);
    }
    for (const code of reportable) {
      expect(getDiagnosticMetadata(code).reportable).toBe(true);
    }
  });

  it('redacts secrets and PII in detail and cause passed to createDiagnostic', () => {
    const diag = createDiagnostic(ErrorCode.API_SCHEMA_CHANGED, {
      detail: 'Unexpected response for alice@contoso.com with Bearer secret-tok-123',
      cause: {
        headers: { Authorization: 'Bearer secret-tok-123' },
        email: 'alice@contoso.com',
      },
    });

    expect(diag.why).not.toContain('alice@contoso.com');
    expect(diag.why).not.toContain('secret-tok-123');
    expect(diag.why).toContain('[REDACTED_EMAIL]');
    expect(diag.why).toContain('Bearer [REDACTED]');

    const cause = diag.cause as { headers: Record<string, string>; email: string };
    expect(cause.headers.Authorization).toBe('[REDACTED]');
    expect(cause.email).toBe('[REDACTED]');
  });
});
