# Configuration, environment, resources, and events reference

Hand-written reference for `config.json` keys, environment variables, MCP resources, and [MCP events](../learn.md#mcp-events).

## `config.json` keys

Auto-created with defaults on first run if missing. Validated by `validateConfig` in `src/config/config.ts`. Invalid values for known keys raise `ConfigError`; unknown legacy keys are silently ignored.

### version

```ts
import type { AppConfig } from '../../src/config/config.js';
const version: AppConfig['version'] = 1;
```

Configuration schema version. Must be `1`.

- **Default**: `1`.
- **Errors**: `ConfigError` for any value other than `1`.
- **Learn**: [Guardrails](../learn.md#guardrails).

### allow_send

```ts
import type { AppConfig } from '../../src/config/config.js';
const allowSend: AppConfig['allow_send'] = false;
```

The [send switch](../learn.md#guardrails). Gates [`send_draft`](tools.md#send_draft), [`send_event_invites`](tools.md#send_event_invites), direct [`reply_mail`](tools.md#reply_mail), [`respond_meeting`](tools.md#respond_meeting) responses, and forwarding rules. Read from disk on each check.

- **Default**: `false`.
- **Errors**: `ConfigError` if not a boolean.
- **Learn**: [Guardrails](../learn.md#guardrails).

## Environment variables

### OUTLOOK_EVENTS

```ts
import { parseEventsEnabled } from '../../src/events/config.js';
const enabled: boolean = parseEventsEnabled(process.env.OUTLOOK_EVENTS);
```

Enables SEP-3415 (`io.modelcontextprotocol/events`) on the [MCP server](../learn.md#tools-and-modes) when set to `1`, `true`, `yes`, or `on` (case-insensitive).

- **Default**: disabled (`"0"`).
- **Learn**: [MCP events](../learn.md#mcp-events).

### OUTLOOK_EVENTS_INTERVAL_MS

```ts
import { clampEventsIntervalMs } from '../../src/events/config.js';
const intervalMs: number = clampEventsIntervalMs(Number(process.env.OUTLOOK_EVENTS_INTERVAL_MS));
```

Polling interval in milliseconds for [MCP events](../learn.md#mcp-events), clamped between `10000` (10 seconds) and `900000` (15 minutes).

- **Default**: `30000`.
- **Learn**: [MCP events](../learn.md#mcp-events).

### OUTLOOK_BROWSER

```ts
import { getBrowserChoice, type BrowserChoice } from '../../src/browser/context.js';
const browser: BrowserChoice = getBrowserChoice();
```

Selects the Playwright browser channel for [`outlook_login`](tools.md#outlook_login) and headless [token](../learn.md#session-and-tokens) refresh: `"chrome"`, `"msedge"`, or `"firefox"`.

- **Default**: `"msedge"` on Windows, `"chrome"` on macOS and Linux.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens).

### MSOUTLOOK_MCP_HOME

```ts
import { appPaths, type AppPaths } from '../../src/config/paths.js';
const paths: AppPaths = appPaths(process.env);
```

Overrides both the configuration directory and the state directory with a single directory path.

- **Default**: unset (uses `%LOCALAPPDATA%\msoutlook-mcp` on Windows, or XDG config and state directories elsewhere).
- **Learn**: [Session and tokens](../learn.md#session-and-tokens).

### LOG_LEVEL

```ts
import { setLogLevel } from '../../src/utils/logger.js';
setLogLevel('info');
```

Sets stderr logger verbosity at process startup: `"error"`, `"warn"`, `"info"`, or `"debug"`.

- **Default**: `"info"`.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

## MCP resources

<a id="outlook-status"></a>
### outlook://status

```json
{
  "hasSession": true,
  "tokenValid": true,
  "tokenExpiry": "2026-12-04T15:00:00.000Z"
}
```

MCP resource exposed via `resources/list` and `resources/read` (`mimeType: "application/json"`). Reports whether a local [session](../learn.md#session-and-tokens) exists and whether an Outlook or Graph [token](../learn.md#session-and-tokens) is currently valid.

- **Learn**: [Session and tokens](../learn.md#session-and-tokens), [Tools and modes](../learn.md#tools-and-modes).

## MCP events

<a id="outlook-mail-new"></a>
### outlook.mail.new

```ts
import { MAIL_NEW_EVENT, EVENT_TYPES } from '../../src/events/event-types.js';
const eventName: string = MAIL_NEW_EVENT;
const descriptor = EVENT_TYPES.find((e) => e.name === MAIL_NEW_EVENT);
```

SEP-3415 event emitted when new mail arrives in a monitored folder (`delivery: ["poll", "push"]`).

- **Arguments**: `{ folder?: string }` (defaults to `"inbox"`).
- **Payload**: `{ messageId, subject, senderName, senderAddress, receivedAt, preview? }`.
- **Learn**: [MCP events](../learn.md#mcp-events).
