# Configuration, environment, resources, and events reference

This reference documents `config.json` keys, environment variables, Model Context Protocol (MCP) resources, and [MCP events](../learn.md#mcp-events).

## `config.json` keys

`msoutlook-mcp` creates `config.json` with default values on first run if the file is missing. `validateConfig` in `src/config/config.ts` validates the file. Invalid values for known keys raise `ConfigError`, and the loader silently ignores unknown legacy keys.

### version

The `version` key sets the configuration schema version and must be `1`.

```ts
import type { AppConfig } from '../../src/config/config.js';
const version: AppConfig['version'] = 1;
```

- **Default**: `1`
- **Errors**: `ConfigError` for any value other than `1`
- **Learn**: [Guardrails](../learn.md#guardrails)

### allow_send

The [send switch](../learn.md#guardrails) gates [`send_draft`](tools.md#send_draft), [`send_event_invites`](tools.md#send_event_invites), direct [`reply_mail`](tools.md#reply_mail), [`respond_meeting`](tools.md#respond_meeting) responses, and forwarding rules. `Guardrails` reads this value from disk on each check.

```ts
import type { AppConfig } from '../../src/config/config.js';
const allowSend: AppConfig['allow_send'] = false;
```

- **Default**: `false`
- **Errors**: `ConfigError` if not a boolean
- **Learn**: [Guardrails](../learn.md#guardrails)

## Environment variables

Environment variables override runtime behavior, paths, browser selection, and logging.

### OUTLOOK_EVENTS

`OUTLOOK_EVENTS` enables SEP-3415 (`io.modelcontextprotocol/events`) on the [MCP server](../learn.md#tools-and-modes) when set to `1`, `true`, `yes`, or `on` (case-insensitive).

```ts
import { parseEventsEnabled } from '../../src/events/config.js';
const enabled: boolean = parseEventsEnabled(process.env.OUTLOOK_EVENTS);
```

- **Default**: disabled (`"0"`)
- **Learn**: [MCP events](../learn.md#mcp-events)

### OUTLOOK_EVENTS_INTERVAL_MS

`OUTLOOK_EVENTS_INTERVAL_MS` sets the polling interval in milliseconds for [MCP events](../learn.md#mcp-events), clamped between `10000` (10 seconds) and `900000` (15 minutes).

```ts
import { clampEventsIntervalMs } from '../../src/events/config.js';
const intervalMs: number = clampEventsIntervalMs(Number(process.env.OUTLOOK_EVENTS_INTERVAL_MS));
```

- **Default**: `30000`
- **Learn**: [MCP events](../learn.md#mcp-events)

### OUTLOOK_BROWSER

`OUTLOOK_BROWSER` selects the Playwright browser channel for [`outlook_login`](tools.md#outlook_login) and headless [token](../learn.md#session-and-tokens) refresh: `"chrome"`, `"msedge"`, or `"firefox"`.

```ts
import { getBrowserChoice, type BrowserChoice } from '../../src/browser/context.js';
const browser: BrowserChoice = getBrowserChoice();
```

- **Default**: `"msedge"` on Windows, `"chrome"` on macOS and Linux
- **Learn**: [Session and tokens](../learn.md#session-and-tokens)

### MSOUTLOOK_MCP_HOME

`MSOUTLOOK_MCP_HOME` overrides both the configuration directory and the state directory with a single directory path.

```ts
import { appPaths, type AppPaths } from '../../src/config/paths.js';
const paths: AppPaths = appPaths(process.env);
```

- **Default**: unset (uses `%LOCALAPPDATA%\msoutlook-mcp` on Windows, or XDG Base Directory config and state directories elsewhere)
- **Learn**: [Session and tokens](../learn.md#session-and-tokens)

### LOG_LEVEL

`LOG_LEVEL` sets stderr logger verbosity at process startup: `"error"`, `"warn"`, `"info"`, or `"debug"`.

```ts
import { setLogLevel } from '../../src/utils/logger.js';
setLogLevel('info');
```

- **Default**: `"info"`
- **Learn**: [Tools and modes](../learn.md#tools-and-modes)

## MCP resources

<a id="outlook-status"></a>
### outlook://status

`outlook://status` is an MCP resource exposed via `resources/list` and `resources/read` (`mimeType: "application/json"`). It reports whether a local [session](../learn.md#session-and-tokens) exists and whether an Outlook or Graph [token](../learn.md#session-and-tokens) is valid.

```json
{
  "hasSession": true,
  "tokenValid": true,
  "tokenExpiry": "2026-12-04T15:00:00.000Z"
}
```

- **Learn**: [Session and tokens](../learn.md#session-and-tokens), [Tools and modes](../learn.md#tools-and-modes)

## MCP events

<a id="outlook-mail-new"></a>
### outlook.mail.new

The server emits `outlook.mail.new` under SEP-3415 when new mail arrives in a monitored folder (`delivery: ["poll", "push"]`).

```ts
import { MAIL_NEW_EVENT, EVENT_TYPES } from '../../src/events/event-types.js';
const eventName: string = MAIL_NEW_EVENT;
const descriptor = EVENT_TYPES.find((e) => e.name === MAIL_NEW_EVENT);
```

- **Arguments**: `{ folder?: string }` (defaults to `"inbox"`)
- **Payload**: `{ messageId, subject, senderName, senderAddress, receivedAt, preview? }`
- **Learn**: [MCP events](../learn.md#mcp-events)
