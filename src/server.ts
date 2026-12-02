/**
 * MCP Server implementation for Microsoft Outlook (Web & Graph API).
 */

import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
  ListResourcesRequestSchema,
  ReadResourceRequestSchema,
  type ServerCapabilities,
} from '@modelcontextprotocol/sdk/types.js';

import { createTools, ToolRegistry, type ToolContext } from './tools/index.js';
import { Guardrails } from './config/guardrails.js';
import { appPaths } from './config/paths.js';
import { refreshCoreTokens } from './auth/token-refresh.js';
import { extractGraphToken } from './auth/token-extractor.js';
import { hasSessionState } from './auth/session-store.js';
import * as log from './utils/logger.js';

const VERSION = '0.2.0';

export class OutlookServer {
  private readonly registry: ToolRegistry;
  private readonly toolContext: ToolContext;

  constructor() {
    const paths = appPaths();
    const guardrails = Guardrails.fromPaths(paths);
    this.toolContext = {
      guardrails,
      paths,
      version: VERSION,
      now: () => new Date(),
    };
    this.registry = createTools(this.toolContext);
  }

  async createServer(): Promise<Server> {
    const server = new Server(
      {
        name: 'msoutlook-mcp',
        version: VERSION,
      },
      {
        capabilities: {
          tools: {},
          resources: {},
        } as ServerCapabilities,
      }
    );

    server.setRequestHandler(ListResourcesRequestSchema, async () => {
      return {
        resources: [
          {
            uri: 'outlook://status',
            name: 'Authentication Status',
            description: 'Current authentication status for Outlook Web and Graph API',
            mimeType: 'application/json',
          },
        ],
      };
    });

    server.setRequestHandler(ReadResourceRequestSchema, async (request) => {
      const { uri } = request.params;
      if (uri === 'outlook://status') {
        const token = extractGraphToken();
        const valid = Boolean(token && token.expiry.getTime() > Date.now());
        return {
          contents: [
            {
              uri,
              mimeType: 'application/json',
              text: JSON.stringify({
                hasSession: hasSessionState(),
                tokenValid: valid,
                tokenExpiry: token ? token.expiry.toISOString() : null,
              }, null, 2),
            },
          ],
        };
      }
      throw new Error(`Unknown resource: ${uri}`);
    });

    server.setRequestHandler(ListToolsRequestSchema, async () => {
      return { tools: this.registry.list() };
    });

    server.setRequestHandler(CallToolRequestSchema, async (request) => {
      const { name, arguments: args } = request.params;

      try {
        let result = await this.registry.call(name, args || {});

        // If auth expired, attempt auto-refresh and retry once
        if (result.isError && (name !== 'outlook_login' && name !== 'outlook_status')) {
          const errData = result.data as any;
          if (errData?.error === 'AUTH_EXPIRED' || errData?.error === 'AUTH_REQUIRED') {
            log.warn('auto-refresh', `Tool ${name} failed with ${errData.error}. Refreshing tokens...`);
            const refreshRes = await refreshCoreTokens();
            if (refreshRes.ok) {
              log.info('auto-refresh', `Tokens refreshed. Retrying ${name}...`);
              result = await this.registry.call(name, args || {});
            }
          }
        }

        return {
          content: [
            {
              type: 'text' as const,
              text: JSON.stringify(result.data, null, 2),
            },
          ],
          isError: result.isError,
        };
      } catch (e) {
        return {
          content: [
            {
              type: 'text' as const,
              text: JSON.stringify({ error: 'INTERNAL_ERROR', message: e instanceof Error ? e.message : String(e) }, null, 2),
            },
          ],
          isError: true,
        };
      }
    });

    return server;
  }

  async start(): Promise<void> {
    const server = await this.createServer();
    const transport = new StdioServerTransport();
    await server.connect(transport);
    log.info('server', `Outlook MCP server running on stdio (v${VERSION})`);
  }
}
