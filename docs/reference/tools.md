# Tools reference

Hand-written reference for every public tool registered by `createTools` and exposed over the [MCP server](../learn.md#tools-and-modes) and [CLI](../learn.md#tools-and-modes).

All tools return a `ToolResponse` (`{ data, isError? }`). On failure, `isError` is `true` and `data` contains `{ error, message, retryable?, suggestions? }`.

## Authentication and health

### outlook_login

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("outlook_login", map[string]any{ "force": false })
	_ = res
}
```

Trigger the interactive browser sign-in flow or refresh an existing [session](../learn.md#session-and-tokens).

- **Parameters**: `force?: boolean` (default `false`) — clear local credentials and sign in from scratch.
- **Returns**: `{ status: "ALREADY_AUTHENTICATED" | "SUCCESS", message }`.
- **Errors**: `LOGIN_FAILED` when browser authentication fails or is cancelled.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens).

### outlook_status

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("outlook_status", map[string]any{})
	_ = res
}
```

Check local [session](../learn.md#session-and-tokens) and [token](../learn.md#session-and-tokens) validity without opening a browser.

- **Parameters**: none.
- **Returns**: `{ has_session, outlook_token, outlook_expiry, graph_token, graph_expiry, substrate_token, status }`, where `status` is `"AUTHENTICATED"`, `"NEEDS_REFRESH"`, or `"NOT_AUTHENTICATED"`.
- **Errors**: `INTERNAL_ERROR` on unexpected storage read failure.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens).

### health_check

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("health_check", map[string]any{})
	_ = res
}
```

Report server version, platform, [session](../learn.md#session-and-tokens) presence, [token](../learn.md#session-and-tokens) validity, and active [guardrails](../learn.md#guardrails).

- **Parameters**: none.
- **Returns**: `{ version, platform, session_present, token_valid, token_expiry, guardrails, status }`.
- **Errors**: `INTERNAL_ERROR` if reading configuration fails.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes), [Guardrails](../learn.md#guardrails).

### guardrails_status

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("guardrails_status", map[string]any{})
	_ = res
}
```

Return the current [send switch](../learn.md#guardrails) policy read from disk.

- **Parameters**: none.
- **Returns**: `{ allow_send_direct, policy }`.
- **Errors**: `INTERNAL_ERROR` if `config.json` is invalid or unreadable.
- **Learn**: [Guardrails](../learn.md#guardrails).

### whoami

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("whoami", map[string]any{})
	_ = res
}
```

Fetch the authenticated Outlook user identity, email address, and unread inbox count.

- **Parameters**: none.
- **Returns**: `{ displayName, email, unreadCount }` (from Graph or Exchange REST).
- **Errors**: `AUTH_REQUIRED` or `AUTH_EXPIRED` when no valid [token](../learn.md#session-and-tokens) is available.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens).

## Mail read and search

### list_folders

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("list_folders", map[string]any{ "max_depth": 3 })
	_ = res
}
```

Return the mailbox folder tree up to `max_depth` levels. Read-only.

- **Parameters**: `max_depth?: integer` (default `3`), `mailbox?: string`.
- **Returns**: `{ folders }` tree with folder IDs, names, and item counts.
- **Errors**: `AUTH_REQUIRED`, `AUTH_EXPIRED`, or API request error.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### list_mail

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("list_mail", map[string]any{ "limit": 20, "unread_only": false, "sort": "newest" })
	_ = res
}
```

List recent mail summaries from a folder without message bodies. Supports [cursor](../learn.md#pagination-and-cursors) pagination.

- **Parameters**: `folder?: string`, `limit?: integer` (default `20`), `unread_only?: boolean` (default `false`), `since_iso?: string`, `sort?: "newest" | "oldest"` (default `"newest"`), `cursor?: string`, `mailbox?: string`.
- **Returns**: `{ items, truncated, coverage, next_cursor? }`.
- **Errors**: `INVALID_ARGUMENT` on malformed cursor or filter; `AUTH_REQUIRED` or `AUTH_EXPIRED` when unauthenticated.
- **Learn**: [Pagination and cursors](../learn.md#pagination-and-cursors).

### read_mail

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("read_mail", map[string]any{ "entry_id": "<entry_id>", "include_html": false, "attachments": "metadata" })
	_ = res
}
```

Read one email by its [entry ID](../learn.md#tools-and-modes), including body, recipients, flags, and attachment metadata or base64 content.

- **Parameters**: `entry_id: string` (required), `include_html?: boolean` (default `false`), `max_body_bytes?: integer`, `attachments?: string` (default `"metadata"`).
- **Returns**: Full message object with body and attachment descriptors.
- **Errors**: `INVALID_ARGUMENT` when `entry_id` is missing; `NOT_FOUND` or `AUTH_EXPIRED` on API failure.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### search_mail

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("search_mail", map[string]any{ "query": "quarterly report", "limit": 20 })
	_ = res
}
```

Search mail across folders by keyword or query string. Supports [cursor](../learn.md#pagination-and-cursors) pagination.

- **Parameters**: `query: string` (required), `folder?: string`, `limit?: integer` (default `20`), `cursor?: string`.
- **Returns**: `{ items, truncated, coverage, next_cursor? }`.
- **Errors**: `INVALID_ARGUMENT` when `query` is empty; `AUTH_REQUIRED` or `AUTH_EXPIRED` when unauthenticated.
- **Learn**: [Pagination and cursors](../learn.md#pagination-and-cursors).

### download_attachment

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("download_attachment", map[string]any{ "entry_id": "<entry_id>", "index": 0, "dest_dir": "./downloads" })
	_ = res
}
```

Save an attachment by message `entry_id` and zero-based attachment `index` to `dest_dir`.

- **Parameters**: `entry_id: string` (required), `index: integer` (required), `dest_dir: string` (required).
- **Returns**: `{ path, name, size }`.
- **Errors**: `INVALID_ARGUMENT` on invalid index or missing arguments; filesystem or API errors.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

## Mail write and actions

### create_draft

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("create_draft", map[string]any{ "to": "alice@example.com", "subject": "Hello", "body": "Body text" })
	_ = res
}
```

Create an unsent [draft](../learn.md#guardrails) in the Drafts folder. Never sends. Checks `to`, `cc`, `bcc`, and `from_mailbox` against [guardrails](../learn.md#guardrails).

- **Parameters**: `to: string` (required), `subject: string` (required), `body: string` (required), `cc?: string`, `bcc?: string`, `html?: boolean` (default `false`), `attachments?: string[]`, `from_mailbox?: string`.
- **Returns**: `{ entry_id, status: "DRAFT_CREATED" }`.
- **Errors**: `ALLOWLIST_BLOCKED` when a recipient or `from_mailbox` violates [guardrails](../learn.md#guardrails); `INVALID_ARGUMENT` on missing fields.
- **Learn**: [Guardrails](../learn.md#guardrails).

### send_draft

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("send_draft", map[string]any{ "entry_id": "<entry_id>", "confirm": true })
	_ = res
}
```

Send an existing [draft](../learn.md#guardrails). Requires `confirm=true` and [`allow_send`](configuration.md#allow_send) enabled.

- **Parameters**: `entry_id: string` (required), `confirm?: boolean` (default `false`).
- **Returns**: `{ entry_id, status: "SENT" }`.
- **Errors**: `CONFIRMATION_REQUIRED`, `ALLOW_SEND_DISABLED`, or `ALLOWLIST_BLOCKED`.
- **Learn**: [Guardrails](../learn.md#guardrails).

### reply_mail

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("reply_mail", map[string]any{ "entry_id": "<entry_id>", "body": "Thanks!", "reply_all": false, "send": false })
	_ = res
}
```

Reply or reply-all to an email. Saves a [draft](../learn.md#guardrails) by default; passing `send: true` additionally requires `confirm=true` and [`allow_send`](configuration.md#allow_send).

- **Parameters**: `entry_id: string` (required), `body: string` (required), `reply_all?: boolean` (default `false`), `html?: boolean` (default `false`), `send?: boolean` (default `false`), `confirm?: boolean` (default `false`).
- **Returns**: `{ entry_id, status: "DRAFT_CREATED" | "SENT" }`.
- **Errors**: `CONFIRMATION_REQUIRED`, `ALLOW_SEND_DISABLED`, or `ALLOWLIST_BLOCKED`.
- **Learn**: [Guardrails](../learn.md#guardrails).

### move_mail

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("move_mail", map[string]any{ "entry_id": "<entry_id>", "folder": "Archive", "confirm": true })
	_ = res
}
```

Move a message to another folder. Requires `confirm=true`.

- **Parameters**: `entry_id: string` (required), `folder: string` (required), `confirm?: boolean` (default `false`).
- **Returns**: `{ entry_id, folder, status: "MOVED" }`.
- **Errors**: `CONFIRMATION_REQUIRED` when `confirm` is not `true`; `NOT_FOUND` on unknown folder or message.
- **Learn**: [Guardrails](../learn.md#guardrails).

### mark_read

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("mark_read", map[string]any{ "entry_id": "<entry_id>", "unread": false, "confirm": true })
	_ = res
}
```

Mark a message as read or unread. Requires `confirm=true`.

- **Parameters**: `entry_id: string` (required), `unread?: boolean` (default `false`), `confirm?: boolean` (default `false`).
- **Returns**: `{ entry_id, unread, status: "UPDATED" }`.
- **Errors**: `CONFIRMATION_REQUIRED` when `confirm` is not `true`.
- **Learn**: [Guardrails](../learn.md#guardrails).

### flag_mail

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("flag_mail", map[string]any{ "entry_id": "<entry_id>", "flag_status": "flagged", "confirm": true })
	_ = res
}
```

Set the flag status on a message. Requires `confirm=true`.

- **Parameters**: `entry_id: string` (required), `flag_status?: string` (default `"flagged"`), `confirm?: boolean` (default `false`).
- **Returns**: `{ entry_id, flag_status, status: "UPDATED" }`.
- **Errors**: `CONFIRMATION_REQUIRED` when `confirm` is not `true`.
- **Learn**: [Guardrails](../learn.md#guardrails).

## Calendar

### list_events

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("list_events", map[string]any{ "days_ahead": 7, "days_back": 0, "limit": 50 })
	_ = res
}
```

List calendar events in a window around now, expanding recurrences. Read-only.

- **Parameters**: `days_ahead?: integer` (default `7`), `days_back?: integer` (default `0`), `limit?: integer` (default `50`), `calendar?: string`.
- **Returns**: `{ events, truncated }`.
- **Errors**: `AUTH_REQUIRED` or `AUTH_EXPIRED` when unauthenticated.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### read_event

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("read_event", map[string]any{ "entry_id": "<entry_id>" })
	_ = res
}
```

Read a single calendar event by its [entry ID](../learn.md#tools-and-modes), including body, attendees, times, and response status.

- **Parameters**: `entry_id: string` (required), `max_body_bytes?: integer`.
- **Returns**: Full event object.
- **Errors**: `INVALID_ARGUMENT` when `entry_id` is missing; `NOT_FOUND` on unknown ID.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### find_freeslots

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("find_freeslots", map[string]any{ "duration_minutes": 30, "days_ahead": 7, "limit": 10 })
	_ = res
}
```

Find free time slots on your primary calendar.

- **Parameters**: `duration_minutes?: integer` (default `30`), `days_ahead?: integer` (default `7`), `limit?: integer` (default `10`).
- **Returns**: `{ slots }` array of `{ start, end }`.
- **Errors**: `AUTH_REQUIRED` or `AUTH_EXPIRED` when unauthenticated.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### find_freeslots_multi

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("find_freeslots_multi", map[string]any{ "attendees": "alice@example.com,bob@example.com", "duration_minutes": 30 })
	_ = res
}
```

Find overlapping free time slots for yourself and multiple attendees.

- **Parameters**: `attendees: string` (required), `duration_minutes?: integer` (default `30`), `days_ahead?: integer` (default `7`), `limit?: integer` (default `10`).
- **Returns**: `{ slots }` array of overlapping free windows.
- **Errors**: `INVALID_ARGUMENT` when `attendees` is empty; `AUTH_REQUIRED` or `AUTH_EXPIRED`.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### create_event_draft

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("create_event_draft", map[string]any{
  "subject": "Sync",
  "start": "2026-12-05T10:00:00Z",
  "end": "2026-12-05T10:30:00Z",
  "attendees": "alice@example.com",
})
	_ = res
}
```

Create a [draft](../learn.md#guardrails) calendar event without sending invitations.

- **Parameters**: `subject: string` (required), `start: string` (required), `end: string` (required), `location?: string`, `body?: string`, `attendees?: string`.
- **Returns**: `{ entry_id, status: "DRAFT_CREATED" }`.
- **Errors**: `ALLOWLIST_BLOCKED` or `INVALID_ARGUMENT`.
- **Learn**: [Guardrails](../learn.md#guardrails).

### send_event_invites

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("send_event_invites", map[string]any{ "entry_id": "<entry_id>", "confirm": true })
	_ = res
}
```

Send meeting invitations for a draft calendar event. Requires `confirm=true` and [`allow_send`](configuration.md#allow_send) enabled.

- **Parameters**: `entry_id: string` (required), `confirm?: boolean` (default `false`).
- **Returns**: `{ entry_id, status: "INVITES_SENT" }`.
- **Errors**: `CONFIRMATION_REQUIRED`, `ALLOW_SEND_DISABLED`, or `ALLOWLIST_BLOCKED`.
- **Learn**: [Guardrails](../learn.md#guardrails).

### respond_meeting

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("respond_meeting", map[string]any{ "entry_id": "<entry_id>", "response": "accept", "send_response": true, "confirm": true })
	_ = res
}
```

Respond to a meeting invitation (`accept`, `decline`, or `tentative`). Requires `confirm=true`; sending a response message also requires [`allow_send`](configuration.md#allow_send).

- **Parameters**: `entry_id: string` (required), `response: string` (required), `send_response?: boolean` (default `true`), `comment?: string`, `confirm?: boolean` (default `false`).
- **Returns**: `{ entry_id, response, status: "RESPONDED" }`.
- **Errors**: `CONFIRMATION_REQUIRED`, `ALLOW_SEND_DISABLED`, or `INVALID_ARGUMENT`.
- **Learn**: [Guardrails](../learn.md#guardrails).

## Rules and contacts

### list_rules

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("list_rules", map[string]any{})
	_ = res
}
```

List inbox rules and their enabled status. Read-only.

- **Parameters**: none.
- **Returns**: `{ rules }`.
- **Errors**: `AUTH_REQUIRED` or `AUTH_EXPIRED`.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### create_rule

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("create_rule", map[string]any{
		"name":       "Archive newsletters",
		"conditions": map[string]any{"senderContains": []any{"newsletter"}},
		"actions":    map[string]any{"moveToFolder": "Archive"},
		"confirm":    true,
	})
	_ = res
}
```

Create an inbox rule. Requires `confirm=true`; rules with `forward_to` also require [`allow_send`](configuration.md#allow_send).

- **Parameters**: `name: string` (required), `sequence?: integer` (default `1`), `conditions: object` (required), `actions: object` (required), `confirm?: boolean` (default `false`).
- **Returns**: `{ rule_id, status: "CREATED" }`.
- **Errors**: `CONFIRMATION_REQUIRED`, `ALLOW_SEND_DISABLED`, `ALLOWLIST_BLOCKED`, or `INVALID_ARGUMENT`.
- **Learn**: [Guardrails](../learn.md#guardrails).

### toggle_rule

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("toggle_rule", map[string]any{ "rule_id": "<rule_id>", "enabled": true, "confirm": true })
	_ = res
}
```

Enable or disable an existing inbox rule. Requires `confirm=true`.

- **Parameters**: `rule_id: string` (required), `enabled: boolean` (required), `confirm?: boolean` (default `false`).
- **Returns**: `{ rule_id, enabled, status: "UPDATED" }`.
- **Errors**: `CONFIRMATION_REQUIRED` or `ALLOW_SEND_DISABLED` (when enabling a forwarding rule).
- **Learn**: [Guardrails](../learn.md#guardrails).

### delete_rule

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("delete_rule", map[string]any{ "rule_id": "<rule_id>", "confirm": true })
	_ = res
}
```

Delete an inbox rule. Requires `confirm=true`.

- **Parameters**: `rule_id: string` (required), `confirm?: boolean` (default `false`).
- **Returns**: `{ rule_id, status: "DELETED" }`.
- **Errors**: `CONFIRMATION_REQUIRED` or `NOT_FOUND`.
- **Learn**: [Guardrails](../learn.md#guardrails).

### search_contacts

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("search_contacts", map[string]any{ "query": "Sarah", "limit": 20 })
	_ = res
}
```

Search personal and organizational contacts by name or email address. Read-only.

- **Parameters**: `query: string` (required), `limit?: integer` (default `20`).
- **Returns**: `{ contacts }`.
- **Errors**: `INVALID_ARGUMENT` when `query` is empty; `AUTH_REQUIRED` or `AUTH_EXPIRED`.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### get_contact_details

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("get_contact_details", map[string]any{ "entry_id": "<entry_id>" })
	_ = res
}
```

Retrieve contact details by [entry ID](../learn.md#tools-and-modes). Read-only.

- **Parameters**: `entry_id: string` (required).
- **Returns**: Contact object with name, email addresses, and phone numbers.
- **Errors**: `INVALID_ARGUMENT` when `entry_id` is missing; `NOT_FOUND`.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).
