import { describe, it, expect } from 'vitest';
import { parseEventsEnabled, clampEventsIntervalMs, resolveEventsConfig } from './config.js';
import { EventsService } from './service.js';
import { MAIL_NEW_EVENT } from './event-types.js';

describe('MCP Events', () => {
  it('parses environment toggle correctly', () => {
    expect(parseEventsEnabled('1')).toBe(true);
    expect(parseEventsEnabled('true')).toBe(true);
    expect(parseEventsEnabled('yes')).toBe(true);
    expect(parseEventsEnabled('on')).toBe(true);
    expect(parseEventsEnabled('0')).toBe(false);
    expect(parseEventsEnabled('false')).toBe(false);
    expect(parseEventsEnabled(undefined)).toBe(false);
  });

  it('clamps interval values', () => {
    expect(clampEventsIntervalMs(undefined)).toBe(30000);
    expect(clampEventsIntervalMs(5000)).toBe(10000);
    expect(clampEventsIntervalMs(60000)).toBe(60000);
  });

  it('resolves config from env', () => {
    const config = resolveEventsConfig({
      OUTLOOK_EVENTS: '1',
      OUTLOOK_EVENTS_INTERVAL_MS: '20000',
    });
    expect(config.enabled).toBe(true);
    expect(config.intervalMs).toBe(20000);
  });

  it('lists event types', () => {
    const service = new EventsService({ enabled: true, intervalMs: 30000 });
    const list = service.list();
    expect(list.length).toBe(1);
    expect(list[0].name).toBe(MAIL_NEW_EVENT);
  });
});
