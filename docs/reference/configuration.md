# Configuration, environment, resources, and events reference

This reference documents `config.json` keys, environment variables, Model Context Protocol (MCP) resources, and [MCP events](../learn.md#mcp-events).

## `config.json` keys

`msoutlook-mcp` creates `config.json` with default values on first run if the file is missing. The file contains only `version` and `allow_send`; legacy keys such as `allowed_recipients` and `shared_mailboxes` are silently ignored and have no effect. `ValidateConfig` in `internal/config/config.go` validates the file, and invalid values for known keys raise `ConfigError`.

### version

The `version` key sets the configuration schema version and must be `1`.

```go
import "github.com/t128n/msoutlook-mcp/internal/config"

const version = config.ConfigVersion
```

- **Default**: `1`
- **Errors**: `ConfigError` for any value other than `1`
- **Learn**: [Guardrails](../learn.md#guardrails)

### allow_send

The [send switch](../learn.md#guardrails) gates [`send_draft`](tools.md#send_draft), [`send_event_invites`](tools.md#send_event_invites), direct [`reply_mail`](tools.md#reply_mail) with `send=true`, [`forward_mail`](tools.md#forward_mail) with `send=true`, [`respond_meeting`](tools.md#respond_meeting) when `send_response` is true, [`update_event`](tools.md#update_event), [`delete_event`](tools.md#delete_event), and [`cancel_event`](tools.md#cancel_event). `Guardrails` reads this value from disk on each check.

Use [`set_allow_send`](tools.md#set_allow_send) with `enabled` and `confirm=true` to update `allow_send` in `config.json` without editing the file manually; it persists the value and reports the refreshed policy.

```go
import "github.com/t128n/msoutlook-mcp/internal/config"

var allowSend = config.DefaultConfig.AllowSend
```

- **Default**: `false`
- **Errors**: `ConfigError` if not a boolean
- **Learn**: [Guardrails](../learn.md#guardrails)

## Environment variables

Environment variables override runtime behavior, paths, browser selection, and logging.

### OUTLOOK_EVENTS

`OUTLOOK_EVENTS` enables SEP-3415 (`io.modelcontextprotocol/events`) on the [MCP server](../learn.md#tools-and-modes) when set to `1`, `true`, `yes`, or `on` (case-insensitive).

```go
import (
	"os"

	"github.com/t128n/msoutlook-mcp/internal/events"
)

func eventsEnabledExample() {
	enabled := events.ParseEventsEnabled(os.Getenv("OUTLOOK_EVENTS"))
	_ = enabled
}
```

- **Default**: disabled (`"0"`)
- **Learn**: [MCP events](../learn.md#mcp-events)

### OUTLOOK_EVENTS_INTERVAL_MS

`OUTLOOK_EVENTS_INTERVAL_MS` sets the polling interval in milliseconds for [MCP events](../learn.md#mcp-events), clamped between `10000` (10 seconds) and `900000` (15 minutes).

```go
import "github.com/t128n/msoutlook-mcp/internal/events"

var intervalMs = events.ClampEventsIntervalMs(30000, true)
```

- **Default**: `30000`
- **Learn**: [MCP events](../learn.md#mcp-events)

### OUTLOOK_BROWSER

`OUTLOOK_BROWSER` selects the preferred browser channel for [`outlook_login`](tools.md#outlook_login) and headless [token](../learn.md#session-and-tokens) refresh: `"chrome"`, `"msedge"`, or `"firefox"`. Browser launches try pre-installed Chromium-compatible browsers (the selected channel first, then other installed Chrome, Edge, or Chromium binaries) in headless mode when possible before falling back to a cached or downloaded Playwright browser. Firefox requests use the Firefox profile with a Chromium-compatible fallback browser.

```go
import "github.com/t128n/msoutlook-mcp/internal/browser"

var browserChoice = browser.GetBrowserChoice()
```

- **Default**: `"msedge"` on Windows, `"chrome"` on macOS and Linux
- **Learn**: [Session and tokens](../learn.md#session-and-tokens)

### MSOUTLOOK_MCP_HOME

`MSOUTLOOK_MCP_HOME` overrides both the configuration directory and the state directory with a single directory path.

```go
import "github.com/t128n/msoutlook-mcp/internal/config"

var paths = config.DefaultPaths()
```

- **Default**: unset (uses `%LOCALAPPDATA%\msoutlook-mcp` on Windows, or XDG Base Directory config and state directories elsewhere)
- **Learn**: [Session and tokens](../learn.md#session-and-tokens)

### LOG_LEVEL

`LOG_LEVEL` sets stderr logger verbosity at process startup: `"error"`, `"warn"`, `"info"`, or `"debug"`.

```go
import "github.com/t128n/msoutlook-mcp/internal/utils"

func logLevelExample() {
	utils.SetLogLevel(utils.LevelInfo)
}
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

```go
import "github.com/t128n/msoutlook-mcp/internal/events"

var eventName = events.MailNewEvent
var descriptor = events.EventTypes[0]
```

- **Arguments**: `{ folder?: string }` (defaults to `"inbox"`)
- **Payload**: `{ messageId, subject, senderName, senderAddress, receivedAt, preview? }`
- **Learn**: [MCP events](../learn.md#mcp-events)
