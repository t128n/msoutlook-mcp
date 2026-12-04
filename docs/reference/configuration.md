# Configuration, environment, resources, and events reference

Hand-written reference for `config.json` keys, environment variables, MCP resources, and [MCP events](../learn.md#mcp-events).

## `config.json` keys

Validated by `validateConfig` in `src/config/config.ts`. Invalid values raise `ConfigError`.

### version

```ts
import type { AppConfig } from '../../src/config/config.js';
const version: AppConfig['version'] = 1;
```

Configuration schema version. Must be `1`.

- **Default**: `1`.
- **Errors**: `ConfigError` for any value other than `1`.
- **Learn**: [Guardrails](../learn.md#guardrails).

### port

```ts
import type { AppConfig } from '../../src/config/config.js';
const port: AppConfig['port'] = 28471;
```

Loopback port number stored in `config.json`. Must be an integer between `1` and `65535`.

- **Default**: `28471`.
- **Errors**: `ConfigError` when outside `1..65535` or non-integer.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### allow_send

```ts
import type { AppConfig } from '../../src/config/config.js';
const allowSend: AppConfig['allow_send'] = false;
```

The [send switch](../learn.md#guardrails). Gates [`send_draft`](tools.md#send_draft), [`send_event_invites`](tools.md#send_event_invites), direct [`reply_mail`](tools.md#reply_mail), [`respond_meeting`](tools.md#respond_meeting) responses, and forwarding rules. Read from disk on each check.

- **Default**: `false`.
- **Errors**: `ConfigError` if not a boolean.
- **Learn**: [Guardrails](../learn.md#guardrails).

### allowed_recipients

```ts
import type { AppConfig } from '../../src/config/config.js';
const allowedRecipients: AppConfig['allowed_recipients'] = ['example.com', '*@partner.example.net'];
```

The [allowlist](../learn.md#guardrails) of permitted recipient patterns: exact email address, domain, `*@domain`, `*.domain`, or `/regex/`. An empty array permits all recipients.

- **Default**: `[]`.
- **Errors**: `ConfigError` if not a string array or if any `/regex/` fails to compile.
- **Learn**: [Guardrails](../learn.md#guardrails).

### shared_mailboxes

```ts
import type { AppConfig } from '../../src/config/config.js';
const sharedMailboxes: AppConfig['shared_mailboxes'] = ['team@example.com'];
```

List of shared mailbox addresses permitted in `from_mailbox` on [`create_draft`](tools.md#create_draft) and [`reply_mail`](tools.md#reply_mail). Normalized to lowercase.

- **Default**: `[]`.
- **Errors**: `ConfigError` if not a string array.
- **Learn**: [Guardrails](../learn.md#guardrails).

### auto_launch_outlook

```ts
import type { AppConfig } from '../../src/config/config.js';
const autoLaunch: AppConfig['auto_launch_outlook'] = false;
```

Reserved flag for automatic Outlook launch behavior.

- **Default**: `false`.
- **Errors**: `ConfigError` if not a boolean.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### start_outlook_at_logon

```ts
import type { AppConfig } from '../../src/config/config.js';
const startAtLogon: AppConfig['start_outlook_at_logon'] = true;
```

Reserved flag indicating whether Outlook starts at user logon.

- **Default**: `true`.
- **Errors**: `ConfigError` if not a boolean.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### poll_interval_ms

```ts
import type { AppConfig } from '../../src/config/config.js';
const pollIntervalMs: AppConfig['poll_interval_ms'] = 30_000;
```

Default polling interval in milliseconds stored in `config.json`. Must be an integer between `1000` and `3600000`.

- **Default**: `30000`.
- **Errors**: `ConfigError` when outside `1000..3600000` or non-integer.
- **Learn**: [MCP events](../learn.md#mcp-events).

### event_folders

```ts
import type { AppConfig } from '../../src/config/config.js';
const eventFolders: AppConfig['event_folders'] = ['inbox'];
```

Mail folders configured for event monitoring.

- **Default**: `["inbox"]`.
- **Errors**: `ConfigError` if not a string array.
- **Learn**: [MCP events](../learn.md#mcp-events).

### log_level

```ts
import type { AppConfig } from '../../src/config/config.js';
const logLevel: AppConfig['log_level'] = 'info';
```

Configured log verbosity: `"debug"`, `"info"`, `"warn"`, or `"error"`.

- **Default**: `"info"`.
- **Errors**: `ConfigError` for any other value.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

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
