# Learn

`msoutlook-mcp` connects AI assistants and shell scripts to Microsoft Outlook without Azure app registration, Graph admin consent, or classic desktop COM.

## Why msoutlook-mcp

Automating Microsoft Outlook usually hits one of two walls. Registering an Azure AD application requires tenant admin consent, and Windows COM automation locks you to classic desktop Outlook on Windows.

`msoutlook-mcp` bridges that gap. It signs in through a standard browser flow, extracts your user session credentials, and calls Microsoft Graph and Exchange REST directly on macOS, Linux, and Windows.

<details>
<summary>Aside: supported Outlook accounts and platforms</summary>

`msoutlook-mcp` works with Microsoft 365 work or school accounts and personal Outlook.com accounts on Go 1.24+. It prefers Google Chrome on macOS and Linux, or Microsoft Edge on Windows, unless [`OUTLOOK_BROWSER`](reference/configuration.md#outlook_browser) overrides the choice. When the preferred browser is unavailable, it tries other pre-installed Chrome, Edge, or Chromium browsers—including headless launches—before using a cached or downloaded Playwright browser.

</details>

See [Session and tokens](#session-and-tokens) to learn how extracted credentials power every [tool](#tools-and-modes).

## Session and tokens

Opening a browser window for every email or calendar request is slow and breaks headless automation. Re-entering credentials on every run also interrupts background workflows.

A **session** solves this by persisting your browser cookies and Microsoft Authentication Library (MSAL) cache entries under `$XDG_STATE_HOME/msoutlook-mcp` (`~/.local/state/msoutlook-mcp` by default on macOS and Linux, `%LOCALAPPDATA%\msoutlook-mcp` on Windows, or [`MSOUTLOOK_MCP_HOME`](reference/configuration.md#msoutlook_mcp_home)) with Advanced Encryption Standard 256-bit Galois/Counter Mode (AES-256-GCM) encryption. When you call [`outlook_login`](reference/tools.md#outlook_login), the server extracts short-lived Open Authorization 2.0 (OAuth2) **tokens** (the Outlook service token, the Microsoft Graph token, and the Substrate token) from that session. Routine calls run over HTTP without launching a browser. Expiring tokens refresh over HTTP against `login.microsoftonline.com`, falling back to headless browser single sign-on (SSO) only when needed.

The following example checks session state and reads the Outlook and Graph tokens:

```go
import "github.com/t128n/msoutlook-mcp/internal/auth"

func sessionExample() {
	ready := auth.HasSessionState()
	outlook := auth.ExtractOutlookServiceToken(nil)
	graph := auth.ExtractGraphToken(nil)
	_, _, _ = ready, outlook, graph
}
```

<details>
<summary>Aside: overriding the storage directory</summary>

Set [`MSOUTLOOK_MCP_HOME`](reference/configuration.md#msoutlook_mcp_home) to redirect config and state files to a custom directory. Tests use this variable to isolate session state.

</details>

Next, [Tools and modes](#tools-and-modes) explains how the MCP server and CLI share one registry.

## Tools and modes

Assistants speak Model Context Protocol (MCP) over stdio, while shell scripts and terminal users invoke commands directly. Maintaining separate implementations for each transport would cause drift.

`msoutlook-mcp` exposes one **tool** registry across two modes:

- **MCP server**: `msoutlook-mcp` runs over stdio, exposes 29 tools, serves the [`outlook://status`](reference/configuration.md#outlook-status) resource, and retries once after refreshing expired tokens.
- **CLI**: `msoutlook` parses `--key value` flags and calls the exact same tool registry.

The following example initializes the shared tool registry and lists its tool names:

```go
import (
	"time"

	"github.com/t128n/msoutlook-mcp/internal/config"
	"github.com/t128n/msoutlook-mcp/internal/tools"
)

func registryExample() {
	paths := config.DefaultPaths()
	registry := tools.CreateTools(tools.ToolContext{
		Guardrails: config.GuardrailsFromPaths(paths),
		Paths:      paths,
		Version:    "0.3.1",
		Now:        time.Now,
	})
	names := registry.List()
	_ = names
}
```

See [Guardrails](#guardrails) for how the registry enforces write safety across both modes.

## Guardrails

An autonomous assistant with write access to your mailbox can send messages to wrong recipients or alter rules without review. Relying on prompt instructions alone cannot enforce safety.

A **guardrail** enforces safety in code before any outgoing or destructive action runs:

- **Draft first**: [`create_draft`](reference/tools.md#create_draft) and [`create_event_draft`](reference/tools.md#create_event_draft) save a **draft** without sending.
- **Send switch**: [`allow_send`](reference/configuration.md#allow_send) defaults to `false` in auto-created `config.json`, blocking [`send_draft`](reference/tools.md#send_draft), [`send_event_invites`](reference/tools.md#send_event_invites), direct [`reply_mail`](reference/tools.md#reply_mail), and [`respond_meeting`](reference/tools.md#respond_meeting) responses.
- **Confirmation flag**: State-changing tools such as [`send_draft`](reference/tools.md#send_draft), [`move_mail`](reference/tools.md#move_mail), [`mark_read`](reference/tools.md#mark_read), [`flag_mail`](reference/tools.md#flag_mail), [`create_rule`](reference/tools.md#create_rule), [`toggle_rule`](reference/tools.md#toggle_rule), and [`delete_rule`](reference/tools.md#delete_rule) require `confirm=true`.

The following example creates a `Guardrails` instance with sending disabled:

```go
import "github.com/t128n/msoutlook-mcp/internal/config"

func guardrailsExample() {
	guardrails := config.NewGuardrails(config.Config{Version: 1, AllowSend: false})
	check, _ := guardrails.CanSend()
	_ = check
}
```

<details>
<summary>Aside: disk-time checks</summary>

`Guardrails` reads `config.json` from disk on every check, so edits to [`allow_send`](reference/configuration.md#allow_send) take effect without restarting the server.

</details>

See [Pagination and cursors](#pagination-and-cursors) for how large mailboxes return pages without gaps.

## Pagination and cursors

Mailboxes hold thousands of messages. Returning every message in one response exceeds context limits, while integer offsets skip or duplicate items when new mail arrives.

[`list_mail`](reference/tools.md#list_mail) and [`search_mail`](reference/tools.md#search_mail) solve this with an opaque **cursor** and explicit truncation metadata. When a page hits `limit`, the response sets `truncated: true` and returns `next_cursor`. Passing that `next_cursor` back with the same query continues from the exact boundary without gaps or duplicates.

The following example registers [`list_mail`](reference/tools.md#list_mail) on a tool registry:

```go
import (
	"time"

	"github.com/t128n/msoutlook-mcp/internal/config"
	"github.com/t128n/msoutlook-mcp/internal/tools"
)

func paginationExample() {
	registry := tools.CreateTools(tools.ToolContext{
		Guardrails: config.NewGuardrails(config.DefaultConfig),
		Paths:      config.DefaultPaths(),
		Version:    "0.3.1",
		Now:        time.Now,
	})
	hasListMail := registry.Has("list_mail")
	_ = hasListMail
}
```

See the [Paginate mail guide](guides/paginate-mail.md) for the step-by-step paging loop.

## MCP events

Polling [`list_mail`](reference/tools.md#list_mail) repeatedly wastes requests and forces clients to track timestamps by hand.

An **MCP event** moves that work into the server under SEP-3415 (`io.modelcontextprotocol/events`). When [`OUTLOOK_EVENTS`](reference/configuration.md#outlook_events) is enabled, the server advertises `events/list`, `events/poll`, and `events/stream` and emits [`outlook.mail.new`](reference/configuration.md#outlook-mail-new) occurrences with an incremental cursor.

The following example parses an event configuration from environment variables:

```go
import "github.com/t128n/msoutlook-mcp/internal/events"

func eventsExample() {
	eventsConfig := events.ResolveEventsConfig(map[string]string{
		"OUTLOOK_EVENTS":             "1",
		"OUTLOOK_EVENTS_INTERVAL_MS": "30000",
	})
	_ = eventsConfig
}
```

<details>
<summary>Aside: interval clamping</summary>

[`OUTLOOK_EVENTS_INTERVAL_MS`](reference/configuration.md#outlook_events_interval_ms) defaults to `30000` ms and is clamped between `10000` ms (10 seconds) and `900000` ms (15 minutes).

</details>

See the [Enable MCP Events guide](guides/enable-mcp-events.md) to configure your client for notifications.
