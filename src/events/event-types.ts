/**
 * Event type definitions for MCP Events (SEP-3415).
 */

import { z } from 'zod';

export const MAIL_NEW_EVENT = 'outlook.mail.new';

export type EventTypeName = typeof MAIL_NEW_EVENT;
export type EventDeliveryMode = 'poll' | 'push';

export interface EventTypeDefinition {
  name: EventTypeName;
  description: string;
  delivery: EventDeliveryMode[];
  inputSchema: Record<string, unknown>;
  payloadSchema: Record<string, unknown>;
}

export const MAIL_NEW_PAYLOAD_SCHEMA: Record<string, unknown> = {
  type: 'object',
  properties: {
    messageId: { type: 'string', description: 'Unique message ID' },
    subject: { type: 'string', description: 'Email subject' },
    senderName: { type: 'string', description: 'Sender display name' },
    senderAddress: { type: 'string', description: 'Sender email address' },
    receivedAt: { type: 'string', format: 'date-time', description: 'ISO 8601 receive time' },
    preview: { type: 'string', description: 'Plain-text message preview snippet' },
  },
  required: ['messageId', 'subject', 'senderName', 'senderAddress', 'receivedAt'],
};

export const MailNewArgumentsSchema = z.object({
  folder: z.string().optional(),
});

export const EVENT_TYPES: readonly EventTypeDefinition[] = [
  {
    name: MAIL_NEW_EVENT,
    description: 'Fires when a new email arrives in the user inbox.',
    delivery: ['poll', 'push'],
    inputSchema: {
      type: 'object',
      properties: {
        folder: { type: 'string', description: 'Optional folder name (default: inbox)' },
      },
    },
    payloadSchema: MAIL_NEW_PAYLOAD_SCHEMA,
  },
];
