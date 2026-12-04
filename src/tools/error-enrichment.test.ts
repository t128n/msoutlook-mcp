import { describe, it, expect } from 'vitest';
import {
  ToolRegistry,
  ToolArgumentError,
  fail,
  responseForError,
  tool,
} from './registry.js';
import { ErrorCode, createError } from '../types/errors.js';
import { DIAGNOSTIC_DOCS_BASE } from '../diagnostics/index.js';

describe('MCP tool error enrichment', () => {
  it('enriches non-reportable errors with docsUrl, retryable, suggestions, and omits reportIssue', async () => {
    const registry = new ToolRegistry(
      [
        tool('auth_fail', 'fails with auth', {}, async () => {
          return fail(ErrorCode.AUTH_REQUIRED, 'No valid token found');
        }),
        tool('rate_fail', 'fails with rate limit', {}, async () => {
          throw createError(ErrorCode.RATE_LIMITED, 'Too many requests', {
            retryAfterMs: 5000,
          });
        }),
        tool('arg_fail', 'fails with invalid arg', {}, async () => {
          throw new ToolArgumentError('limit must be between 1 and 100');
        }),
      ],
      { version: '0.3.1' }
    );

    const authRes = await registry.call('auth_fail', {});
    expect(authRes.isError).toBe(true);
    expect(authRes.data).toMatchObject({
      error: 'AUTH_REQUIRED',
      message: 'No valid token found',
      docsUrl: `${DIAGNOSTIC_DOCS_BASE}auth_required`,
      retryable: false,
      suggestions: ['Call outlook_login to authenticate with Microsoft Outlook.'],
    });
    expect((authRes.data as Record<string, unknown>).reportIssue).toBeUndefined();

    const rateRes = await registry.call('rate_fail', {});
    expect(rateRes.isError).toBe(true);
    expect(rateRes.data).toMatchObject({
      error: 'RATE_LIMITED',
      message: 'Too many requests',
      docsUrl: `${DIAGNOSTIC_DOCS_BASE}rate_limited`,
      retryable: true,
    });
    expect((rateRes.data as Record<string, unknown>).reportIssue).toBeUndefined();

    const argRes = await registry.call('arg_fail', {});
    expect(argRes.isError).toBe(true);
    expect(argRes.data).toMatchObject({
      error: 'INVALID_ARGUMENT',
      message: 'limit must be between 1 and 100',
      docsUrl: `${DIAGNOSTIC_DOCS_BASE}invalid_input`,
      retryable: false,
    });
    expect((argRes.data as Record<string, unknown>).reportIssue).toBeUndefined();
  });

  it('includes reportIssue payload for reportable errors with template and newIssueUrl', async () => {
    const registry = new ToolRegistry(
      [
        tool('schema_fail', 'fails with schema drift', {}, async () => {
          return fail(ErrorCode.API_SCHEMA_CHANGED, 'Expected array in Graph response.value', {
            apiContext: 'Microsoft Graph v1.0 /me/messages',
          });
        }),
        tool('crash_fail', 'throws unexpected error', {}, async () => {
          throw new Error('Unexpected null pointer');
        }),
      ],
      { version: '0.3.1' }
    );

    const schemaRes = await registry.call('schema_fail', {});
    expect(schemaRes.isError).toBe(true);
    const data = schemaRes.data as Record<string, any>;
    expect(data.error).toBe('API_SCHEMA_CHANGED');
    expect(data.docsUrl).toBe(`${DIAGNOSTIC_DOCS_BASE}api_schema_changed`);
    expect(data.retryable).toBe(false);
    expect(data.reportIssue).toBeDefined();
    expect(data.reportIssue.repository).toBe('t128n/msoutlook-mcp');
    expect(data.reportIssue.instructions).toMatch(/t128n\/msoutlook-mcp/);
    expect(data.reportIssue.instructions.toLowerCase()).toMatch(/do not include|never include/);
    expect(data.reportIssue.template).toContain('schema_fail');
    expect(data.reportIssue.template).toContain('API_SCHEMA_CHANGED');
    expect(data.reportIssue.template).toContain('0.3.1');
    expect(data.reportIssue.template).toContain('Microsoft Graph v1.0 /me/messages');
    expect(data.reportIssue.template).toContain('Expected array in Graph response.value');

    const url = new URL(data.reportIssue.newIssueUrl);
    expect(url.origin + url.pathname).toBe('https://github.com/t128n/msoutlook-mcp/issues/new');
    expect(url.searchParams.get('template')).toBe('bug_report.yml');
    expect(url.searchParams.get('title')).toContain('API_SCHEMA_CHANGED');
    expect(url.searchParams.get('diagnostic_code')).toBe('API_SCHEMA_CHANGED');
    expect(url.searchParams.get('tool_name')).toBe('schema_fail');
    expect(url.searchParams.get('api_backend')).toBe('Microsoft Graph v1.0');
    expect(url.searchParams.get('error_details')).toContain('Expected array in Graph response.value');
    expect(url.searchParams.get('environment')).toContain('0.3.1');
    expect(url.searchParams.get('environment')).toContain(process.version);
    expect(url.searchParams.get('body')).toBeNull();

    const crashRes = await registry.call('crash_fail', {});
    const crashData = crashRes.data as Record<string, any>;
    expect(crashData.error).toBe('INTERNAL_ERROR');
    expect(crashData.docsUrl).toBe(`${DIAGNOSTIC_DOCS_BASE}unknown`);
    expect(crashData.reportIssue).toBeDefined();
    expect(crashData.reportIssue.repository).toBe('t128n/msoutlook-mcp');
    expect(crashData.reportIssue.template).toContain('crash_fail');

    const crashUrl = new URL(crashData.reportIssue.newIssueUrl);
    expect(crashUrl.searchParams.get('template')).toBe('bug_report.yml');
    expect(crashUrl.searchParams.get('diagnostic_code')).toBe('UNKNOWN');
    expect(crashUrl.searchParams.get('tool_name')).toBe('crash_fail');
    expect(crashUrl.searchParams.get('api_backend')).toBe('Unknown');
    expect(crashUrl.searchParams.get('error_details')).toContain('Unexpected null pointer');
  });

  it('redacts tokens, JWTs, cookies, emails, and sensitive detail fields from error responses and reportIssue', async () => {
    const jwt = 'eyJhbGciOiJSUzI1NiJ9.eyJzdWIiOiJ1c2VyMTIzIn0.c2lnbmF0dXJl';
    const bearer = 'Bearer secret-oauth-token-xyz';
    const cookie = 'Set-Cookie: sessionid=super-secret-cookie-value; HttpOnly';
    const email = 'alice.smith@contoso.com';
    const secretSubject = 'Confidential Merger Plan';
    const secretBody = 'Private email body contents';

    const registry = new ToolRegistry(
      [
        tool('api_fail', 'fails with sensitive upstream error', {}, async () => {
          return fail(
            ErrorCode.API_ERROR,
            `HTTP 500 for ${email} with ${bearer} and ${jwt} (${cookie})`,
            {
              subject: secretSubject,
              body: secretBody,
              headers: { Authorization: bearer },
            }
          );
        }),
      ],
      { version: '0.3.1' }
    );

    const res = await registry.call('api_fail', {});
    expect(res.isError).toBe(true);

    const serialized = JSON.stringify(res.data);
    expect(serialized).not.toContain(jwt);
    expect(serialized).not.toContain('secret-oauth-token-xyz');
    expect(serialized).not.toContain('super-secret-cookie-value');
    expect(serialized).not.toContain(email);
    expect(serialized).not.toContain(secretSubject);
    expect(serialized).not.toContain(secretBody);

    const data = res.data as Record<string, any>;
    expect(data.message).toContain('[REDACTED_EMAIL]');
    expect(data.message).toContain('Bearer [REDACTED]');
    expect(data.message).toContain('[REDACTED_JWT]');
    expect(data.subject).toBe('[REDACTED]');
    expect(data.body).toBe('[REDACTED]');
    expect(data.headers.Authorization).toBe('[REDACTED]');
    expect(data.reportIssue.template).not.toContain('secret-oauth-token-xyz');
    expect(data.reportIssue.newIssueUrl).not.toContain('secret-oauth-token-xyz');
  });
});
