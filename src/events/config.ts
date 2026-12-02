/**
 * MCP Events configuration for msoutlook-mcp.
 */

export const EVENTS_ENABLED_ENV = 'OUTLOOK_EVENTS';
export const EVENTS_INTERVAL_ENV = 'OUTLOOK_EVENTS_INTERVAL_MS';

export const DEFAULT_EVENTS_INTERVAL_MS = 30_000;
export const MIN_EVENTS_INTERVAL_MS = 10_000;
export const MAX_EVENTS_INTERVAL_MS = 15 * 60 * 1000;

export interface EventsConfig {
  enabled: boolean;
  intervalMs: number;
}

export function parseEventsEnabled(value: string | undefined): boolean {
  return /^(1|true|yes|on)$/i.test((value ?? '').trim());
}

export function clampEventsIntervalMs(value: number | undefined): number {
  if (value === undefined || !Number.isFinite(value) || value <= 0) {
    return DEFAULT_EVENTS_INTERVAL_MS;
  }
  return Math.min(Math.max(Math.floor(value), MIN_EVENTS_INTERVAL_MS), MAX_EVENTS_INTERVAL_MS);
}

export function resolveEventsConfig(env: NodeJS.ProcessEnv = process.env): EventsConfig {
  const rawInterval = env[EVENTS_INTERVAL_ENV];
  const parsedInterval = rawInterval === undefined ? undefined : Number(rawInterval);

  return {
    enabled: parseEventsEnabled(env[EVENTS_ENABLED_ENV]),
    intervalMs: clampEventsIntervalMs(parsedInterval),
  };
}
