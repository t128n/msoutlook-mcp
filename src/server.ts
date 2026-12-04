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

import { createTools, responseForError, ToolRegistry, type ToolContext } from './tools/index.js';
import { Guardrails } from './config/guardrails.js';
import { appPaths } from './config/paths.js';
import { refreshCoreTokens } from './auth/token-refresh.js';
import { extractGraphToken, extractOutlookServiceToken, hasGraphMailScopes } from './auth/token-extractor.js';
import { hasSessionState } from './auth/session-store.js';
import { resolveEventsConfig } from './events/config.js';
import { registerEventHandlers, EVENTS_CAPABILITY, EVENTS_EXTENSION_ID } from './events/register.js';
import * as log from './utils/logger.js';

const VERSION = '0.3.1';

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
    const eventsConfig = resolveEventsConfig();

    const server = new Server(
      {
        name: 'msoutlook-mcp',
        version: VERSION,
      },
      {
        capabilities: {
          tools: {},
          resources: {},
          ...(eventsConfig.enabled
            ? { extensions: { [EVENTS_EXTENSION_ID]: EVENTS_CAPABILITY } }
            : {}),
        } as ServerCapabilities,
      }
    );

    if (eventsConfig.enabled) {
      registerEventHandlers(server, eventsConfig);
      log.info('events', `MCP Events enabled (interval: ${eventsConfig.intervalMs}ms)`);
    }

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
        const outlookToken = extractOutlookServiceToken();
        const graphToken = extractGraphToken();
        const outlookValid = Boolean(outlookToken && outlookToken.expiry.getTime() > Date.now());
        const graphMailValid = Boolean(graphToken && graphToken.expiry.getTime() > Date.now() && hasGraphMailScopes(graphToken.token));
        const token = outlookValid ? outlookToken : (graphMailValid ? graphToken : (outlookToken ?? graphToken));
        const valid = outlookValid || graphMailValid;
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
        const errResponse = responseForError(e, { toolName: name, version: VERSION });
        return {
          content: [
            {
              type: 'text' as const,
              text: JSON.stringify(errResponse.data, null, 2),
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
