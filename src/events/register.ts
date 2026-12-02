/**
 * Registers `io.modelcontextprotocol/events` handlers on MCP Server.
 */

import { z } from 'zod';
import type { Server } from '@modelcontextprotocol/sdk/server/index.js';
import type { RequestHandlerExtra } from '@modelcontextprotocol/sdk/shared/protocol.js';
import type { ServerNotification, ServerRequest, ServerResult } from '@modelcontextprotocol/sdk/types.js';
import type { EventsConfig } from './config.js';
import { EventsService } from './service.js';

export const EVENTS_EXTENSION_ID = 'io.modelcontextprotocol/events';
export const EVENTS_CAPABILITY = { listChanged: false } as const;

const EventsListRequestSchema = z.object({
  method: z.literal('events/list'),
  params: z.object({ cursor: z.string().optional() }).optional(),
});

const EventsPollRequestSchema = z.object({
  method: z.literal('events/poll'),
  params: z.object({
    name: z.string().min(1),
    arguments: z.unknown().optional(),
    cursor: z.string().nullable().optional(),
    maxAgeMs: z.number().int().positive().optional(),
    maxEvents: z.number().int().positive().optional(),
  }),
});

const EventsStreamRequestSchema = z.object({
  method: z.literal('events/stream'),
  params: z.object({
    name: z.string().min(1),
    arguments: z.unknown().optional(),
    cursor: z.string().nullable().optional(),
    maxAgeMs: z.number().int().positive().optional(),
    heartbeatMs: z.number().int().positive().optional(),
  }),
});

function asServerResult(value: unknown): ServerResult {
  return value as ServerResult;
}

function setExtensionHandler<Schema extends z.AnyZodObject>(
  server: Server,
  schema: Schema,
  handler: (
    request: z.output<Schema>,
    extra: RequestHandlerExtra<ServerRequest, ServerNotification>
  ) => Promise<unknown>
): void {
  server.setRequestHandler(
    schema as unknown as Parameters<typeof server.setRequestHandler>[0],
    (req, extra) => handler(req as z.output<Schema>, extra).then(asServerResult)
  );
}

export function registerEventHandlers(server: Server, config: EventsConfig): EventsService {
  const service = new EventsService(config);

  setExtensionHandler(server, EventsListRequestSchema, async () => {
    return {
      events: service.list(),
      nextCursor: null,
    };
  });

  setExtensionHandler(server, EventsPollRequestSchema, async (request) => {
    return service.poll(request.params);
  });

  setExtensionHandler(server, EventsStreamRequestSchema, async (request, extra) => {
    const subscriptionId = extra.signal
      ? (extra as unknown as { requestId?: string | number }).requestId ?? Date.now()
      : Date.now();

    const notify = async (method: string, params: Record<string, unknown>) => {
      await extra.sendNotification({ method, params } as never);
    };

    return service.stream(subscriptionId, request.params, notify, extra.signal);
  });

  return service;
}
