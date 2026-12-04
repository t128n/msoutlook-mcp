import { describe, it, expect, vi, afterEach } from 'vitest';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { OutlookServer } from './server.js';
import { DIAGNOSTIC_DOCS_BASE } from './diagnostics/index.js';
import { ErrorCode, classifyHttpError } from './types/errors.js';
import * as tokenRefresh from './auth/token-refresh.js';
import * as tokenExtractor from './auth/token-extractor.js';

describe('OutlookServer MCP error enrichment seam', () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  async function connectClient() {
    const outlookServer = new OutlookServer();
    const server = await outlookServer.createServer();
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    const client = new Client({ name: 'test-client', version: '1.0.0' }, { capabilities: {} });
    await Promise.all([server.connect(serverTransport), client.connect(clientTransport)]);
    return {
      client,
      close: async () => {
        await client.close();
        await server.close();
      },
    };
  }

  function extractText(res: Awaited<ReturnType<Client['callTool']>>): string {
    const content = res.content as Array<{ type: string; text: string }>;
    return content[0].text;
  }

  it('returns enriched non-reportable diagnostic JSON for unknown tool calls', async () => {
    const { client, close } = await connectClient();
    try {
      const res = await client.callTool({ name: 'nonexistent_tool', arguments: {} });
      expect(res.isError).toBe(true);
      const text = extractText(res);
      const payload = JSON.parse(text);
      expect(payload.error).toBe('INVALID_ARGUMENT');
      expect(payload.docsUrl).toBe(`${DIAGNOSTIC_DOCS_BASE}invalid_input`);
      expect(payload.retryable).toBe(false);
      expect(Array.isArray(payload.suggestions)).toBe(true);
      expect(payload.reportIssue).toBeUndefined();
    } finally {
      await close();
    }
  });

  it('returns enriched reportable diagnostic JSON with redaction when server handler catches an unexpected throw', async () => {
    vi.spyOn(tokenExtractor, 'extractOutlookServiceToken').mockReturnValue(null);
    vi.spyOn(tokenExtractor, 'extractGraphToken').mockReturnValue(null);
    vi.spyOn(tokenRefresh, 'refreshCoreTokens').mockRejectedValue(
      new Error('Refresh crash with Bearer secret-refresh-tok for bob@contoso.com')
    );

    const { client, close } = await connectClient();
    try {
      const res = await client.callTool({ name: 'list_folders', arguments: {} });
      expect(res.isError).toBe(true);
      const text = extractText(res);
      expect(text).not.toContain('secret-refresh-tok');
      expect(text).not.toContain('bob@contoso.com');

      const payload = JSON.parse(text);
      expect(payload.error).toBe('INTERNAL_ERROR');
      expect(payload.docsUrl).toBe(`${DIAGNOSTIC_DOCS_BASE}unknown`);
      expect(payload.message).toContain('Bearer [REDACTED]');
      expect(payload.message).toContain('[REDACTED_EMAIL]');
      expect(payload.reportIssue).toBeDefined();
      expect(payload.reportIssue.repository).toBe('t128n/msoutlook-mcp');
      expect(payload.reportIssue.template).toContain('list_folders');
      expect(payload.reportIssue.newIssueUrl).toContain('https://github.com/t128n/msoutlook-mcp/issues/new');
    } finally {
      await close();
    }
  });

  it('surfaces API_SCHEMA_CHANGED with reportIssue when Graph API returns unexpected shape or invalid JSON', async () => {
    expect(classifyHttpError(200, 'Unexpected response shape: missing value array')).toBe(
      ErrorCode.API_SCHEMA_CHANGED
    );

    vi.spyOn(tokenExtractor, 'extractOutlookServiceToken').mockReturnValue({
      token: 'eyJhbGciOiJSUzI1NiJ9.eyJzdWIiOiJ1c2VyIn0.sig',
      expiry: new Date(Date.now() + 3600_000),
      source: 'outlook',
    } as any);
    vi.spyOn(tokenExtractor, 'extractGraphToken').mockReturnValue(null);

    const fetchSpy = vi.spyOn(globalThis, 'fetch');
    fetchSpy.mockResolvedValueOnce(
      new Response(JSON.stringify({ items: [] }), {
        status: 200,
        headers: { 'content-type': 'application/json' },
      })
    );
    fetchSpy.mockResolvedValueOnce(
      new Response('{not-json', {
        status: 200,
        headers: { 'content-type': 'application/json' },
      })
    );

    const { client, close } = await connectClient();
    try {
      const shapeRes = await client.callTool({ name: 'list_folders', arguments: {} });
      expect(shapeRes.isError).toBe(true);
      const shapePayload = JSON.parse(extractText(shapeRes));
      expect(shapePayload.error).toBe('API_SCHEMA_CHANGED');
      expect(shapePayload.docsUrl).toBe(`${DIAGNOSTIC_DOCS_BASE}api_schema_changed`);
      expect(shapePayload.reportIssue).toBeDefined();
      expect(shapePayload.reportIssue.template).toContain('list_folders');

      const jsonRes = await client.callTool({ name: 'list_folders', arguments: {} });
      expect(jsonRes.isError).toBe(true);
      const jsonPayload = JSON.parse(extractText(jsonRes));
      expect(jsonPayload.error).toBe('API_SCHEMA_CHANGED');
      expect(jsonPayload.reportIssue).toBeDefined();
    } finally {
      await close();
    }
  });
});
