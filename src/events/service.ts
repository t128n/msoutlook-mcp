/**
 * MCP Events service for Outlook.
 */

import { listMail, type MailSummary } from '../api/mail-api.js';
import { type EventsConfig } from './config.js';
import { MAIL_NEW_EVENT, EVENT_TYPES, type EventTypeDefinition } from './event-types.js';
import * as log from '../utils/logger.js';

export type RequestId = string | number;

export interface EventOccurrence {
  type: string;
  occurrenceId: string;
  timestamp: string;
  payload: Record<string, unknown>;
}

export interface PollParams {
  name: string;
  arguments?: unknown;
  cursor?: string | null;
  maxAgeMs?: number;
  maxEvents?: number;
}

export interface PollResult {
  resultType: 'complete';
  events: EventOccurrence[];
  cursor: string;
  truncated: boolean;
  hasMore: boolean;
  nextPollMs: number;
}

export interface StreamParams {
  name: string;
  arguments?: unknown;
  cursor?: string | null;
  maxAgeMs?: number;
  heartbeatMs?: number;
}

export interface StreamResult {
  resultType: 'complete';
  _meta: { 'io.modelcontextprotocol/subscriptionId': RequestId };
}

export type EventNotifier = (method: string, params: Record<string, unknown>) => Promise<void>;

export function sleepUnlessAborted(ms: number, signal: AbortSignal): Promise<void> {
  if (signal.aborted || ms <= 0) return Promise.resolve();
  return new Promise(resolve => {
    const done = (): void => {
      clearTimeout(timer);
      signal.removeEventListener('abort', done);
      resolve();
    };
    const timer = setTimeout(done, ms);
    signal.addEventListener('abort', done, { once: true });
  });
}

export class EventsService {
  constructor(private readonly config: EventsConfig) {}

  list(): readonly EventTypeDefinition[] {
    return EVENT_TYPES;
  }

  async poll(params: PollParams): Promise<PollResult> {
    if (params.name !== MAIL_NEW_EVENT) {
      throw new Error(`Unknown event type "${params.name}"`);
    }

    const now = new Date();
    const cursor = params.cursor || now.toISOString();

    const limit = Math.min(params.maxEvents ?? 20, 100);
    const res = await listMail({
      folder: 'inbox',
      sinceIso: cursor,
      limit,
      sort: 'newest',
    });

    if (!res.ok) {
      throw new Error(`Failed to poll mail: ${res.error.message}`);
    }

    const items = res.value.items;
    let newestIso = cursor;

    const events: EventOccurrence[] = items.map(item => {
      if (item.received_time > newestIso) newestIso = item.received_time;
      return {
        type: MAIL_NEW_EVENT,
        occurrenceId: item.entry_id,
        timestamp: item.received_time,
        payload: {
          messageId: item.entry_id,
          subject: item.subject,
          senderName: item.sender_name,
          senderAddress: item.sender_address,
          receivedAt: item.received_time,
          preview: item.subject,
        },
      };
    });

    return {
      resultType: 'complete',
      events,
      cursor: newestIso,
      truncated: Boolean(res.value.next_cursor),
      hasMore: Boolean(res.value.next_cursor),
      nextPollMs: this.config.intervalMs,
    };
  }

  async stream(
    subscriptionId: RequestId,
    params: StreamParams,
    notify: EventNotifier,
    signal: AbortSignal,
  ): Promise<StreamResult> {
    if (params.name !== MAIL_NEW_EVENT) {
      throw new Error(`Unknown event type "${params.name}"`);
    }

    let cursor = params.cursor || new Date().toISOString();

    // Confirm active stream
    await notify('notifications/events/active', {
      subscriptionId,
      cursor,
    });

    log.debug('events', `Push stream active for ${params.name} (sub: ${subscriptionId})`);

    const runStream = async () => {
      while (!signal.aborted) {
        await sleepUnlessAborted(this.config.intervalMs, signal);
        if (signal.aborted) break;

        try {
          const pollRes = await this.poll({
            name: params.name,
            cursor,
            maxEvents: 20,
          });

          cursor = pollRes.cursor;

          for (const ev of pollRes.events) {
            if (signal.aborted) break;
            await notify('notifications/events/event', {
              subscriptionId,
              event: ev,
              cursor,
            });
          }
        } catch (err) {
          log.warn('events', `Stream poll error: ${err instanceof Error ? err.message : String(err)}`);
        }
      }
    };

    // Run in background without blocking response
    runStream().catch(e => log.error('events', `Stream loop failed: ${e}`));

    return {
      resultType: 'complete',
      _meta: { 'io.modelcontextprotocol/subscriptionId': subscriptionId },
    };
  }
}
