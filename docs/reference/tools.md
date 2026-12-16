# Tools reference

Hand-written reference for every public tool registered by `createTools` and exposed over the [MCP server](../learn.md#tools-and-modes) and [CLI](../learn.md#tools-and-modes).

All tools return a `ToolResponse` (`{ data, isError? }`). On failure, `isError` is `true` and `data` contains `{ error, message, retryable?, suggestions? }`.

Runtime failure codes are the diagnostic catalog codes plus the tool-specific codes `CONFIRM_REQUIRED`, `ALLOW_SEND_DISABLED`, `INVALID_ARGUMENT`, `CONFIG_ERROR`, `LOGIN_FAILED`, and `INTERNAL_ERROR`. Tools that call Microsoft APIs propagate API failure codes such as `AUTH_REQUIRED`, `AUTH_EXPIRED`, `ACCESS_DENIED`, `RATE_LIMITED`, `NOT_FOUND`, `INVALID_INPUT`, `API_ERROR`, `API_SCHEMA_CHANGED`, `NETWORK_ERROR`, `TIMEOUT`, and `UNKNOWN`.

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
- **Errors**: no tool-specific error path; unexpected runtime failures surface as `INTERNAL_ERROR`.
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
- **Returns**: `{ version, platform, session_present, token_valid, token_expiry, guardrails: { allow_send_direct, policy }, status }`, where `status` is `"OK"`, `"NEEDS_REFRESH"`, or `"AUTH_REQUIRED"`.
- **Errors**: `INTERNAL_ERROR` if reading guardrail configuration fails.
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

### set_allow_send

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("set_allow_send", map[string]any{ "enabled": true, "confirm": true })
	_ = res
}
```

Enable or disable the [`allow_send`](configuration.md#allow_send) send switch in `config.json`. Persists `enabled` to disk, updates the in-memory guardrails, and returns the refreshed status. Requires `confirm=true`.

- **Parameters**: `enabled: boolean` (required), `confirm?: boolean` (default `false`).
- **Returns**: `{ ok, allow_send_direct, policy }`, where `ok` is `true` and `allow_send_direct` is the saved value.
- **Errors**: `INVALID_ARGUMENT` when `enabled` is missing or not a valid boolean (`true`, `false`, `1`, `0`, `on`, or `off`), or `confirm` is not a valid boolean; `CONFIRM_REQUIRED` when `confirm` is not `true`; `CONFIG_ERROR` when `config.json` cannot be loaded, saved, or read back (with `hint` when available).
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
- **Returns**: `{ display_name, email, inbox_unread, inbox_total }` (from Graph or Exchange REST).
- **Errors**: API failure codes such as `AUTH_REQUIRED` or `AUTH_EXPIRED` when no valid [token](../learn.md#session-and-tokens) is available.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens).

## Mail read and search

### list_folders

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("list_folders", map[string]any{ "max_depth": 3, "mailbox": "shared@example.com" })
	_ = res
}
```

Return the mailbox folder tree up to `max_depth` levels, optionally for a shared mailbox. Read-only.

- **Parameters**: `max_depth?: integer` (default `3`, range `1`–`6`), `mailbox?: string` (shared mailbox SMTP address; routes requests to `/users/{mailbox}`).
- **Returns**: `{ folders }` where `folders` is an array of `{ id, name, unread_count, total_count, parent_id, children }` trees. Each folder's `children` is a nested array of the same shape (empty at the depth limit); top-level folders have an empty `parent_id`.
- **Errors**: `INVALID_ARGUMENT` for out-of-range or malformed arguments; API failure codes (`AUTH_REQUIRED`, `AUTH_EXPIRED`, `ACCESS_DENIED`, `NOT_FOUND`, `API_ERROR`, `API_SCHEMA_CHANGED`, `NETWORK_ERROR`, `TIMEOUT`, `UNKNOWN`).
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### list_mail

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("list_mail", map[string]any{ "limit": 20, "unread_only": false, "sort": "newest" })
	_ = res
}
```

List recent mail summaries from a folder without message bodies. Supports skip-offset [cursor](../learn.md#pagination-and-cursors) pagination and optional shared mailboxes.

- **Parameters**: `folder?: string` (default `"inbox"`), `limit?: integer` (default `20`, range `1`–`100`), `unread_only?: boolean` (default `false`), `since_iso?: string` (only mail received at or after this ISO 8601 time), `sort?: "newest" | "oldest"` (default `"newest"`), `cursor?: string` (non-negative integer skip offset; must contain only digits), `mailbox?: string` (shared mailbox SMTP address).
- **Returns**: `{ folder, count, truncated, coverage, items, next_cursor? }`. Each item is `{ entry_id, subject, sender_name, sender_address, to, cc, received_time, has_attachments, is_read, importance, conversation_id, flag_status }`. `coverage` is `{ oldest_received, newest_received }` (both `null` when empty). `truncated` is `true` and `next_cursor` is a string skip offset when more items exist; `next_cursor` is omitted on the final page.
- **Errors**: `INVALID_ARGUMENT` on malformed cursor or filter arguments; API failure codes such as `AUTH_REQUIRED` or `AUTH_EXPIRED` when unauthenticated.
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

- **Parameters**: `entry_id: string` (required), `include_html?: boolean` (default `false`), `max_body_bytes?: integer` (default `50000`, range `0`–`500000`; `0` disables truncation), `attachments?: "none" | "metadata" | "base64"` (default `"metadata"`).
- **Returns**: Message summary fields (`entry_id`, `subject`, `sender_name`, `sender_address`, `to`, `cc`, `received_time`, `has_attachments`, `is_read`, `importance`, `conversation_id`, `flag_status`) plus `body`, `bcc`, and `attachments`. Each attachment descriptor has `{ is_inline, id?, name?, size?, content_type?, data_base64? }`; `data_base64` is present only with `attachments: "base64"` and stored content bytes. Attachment descriptors are always included. With `include_html: true` and an HTML message, `body_html` also contains the raw HTML.
- **Errors**: `INVALID_ARGUMENT` when `entry_id` is missing or another argument is malformed; API failure codes such as `NOT_FOUND` or `AUTH_EXPIRED`.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### search_mail

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("search_mail", map[string]any{ "query": "quarterly report", "folder": "inbox", "limit": 20 })
	_ = res
}
```

Search mail across the mailbox or inside one folder by keyword or query string. Supports [cursor](../learn.md#pagination-and-cursors) pagination using the returned Graph next-link URL.

- **Parameters**: `query: string` (required), `folder?: string` (optional folder name or ID; omitted searches the entire mailbox), `limit?: integer` (default `20`, range `1`–`100`), `cursor?: string` (opaque `next_cursor` HTTPS URL on `graph.microsoft.com` or `outlook.office.com`).
- **Returns**: `{ query, count, truncated, items, next_cursor? }`. Items use the same summary shape as `list_mail`. `truncated` is `true` and `next_cursor` is the Graph `@odata.nextLink` URL when present; `next_cursor` is omitted otherwise.
- **Errors**: `INVALID_ARGUMENT` when `query` is empty or `cursor` is not an allowed HTTPS URL; API failure codes such as `AUTH_REQUIRED` or `AUTH_EXPIRED` when unauthenticated.
- **Learn**: [Pagination and cursors](../learn.md#pagination-and-cursors).

### download_attachment

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("download_attachment", map[string]any{ "entry_id": "<entry_id>", "index": 0, "dest_dir": "./downloads" })
	_ = res
}
```

Save an attachment by message `entry_id` and zero-based attachment `index` to `dest_dir`, creating the directory if needed. Uses the attachment filename, or `attachment_<index>` when the filename is empty, and refuses unsafe names containing path separators, `.`/`..`, or NUL bytes.

- **Parameters**: `entry_id: string` (required), `index: integer` (required, range `0`–`100`), `dest_dir: string` (required).
- **Returns**: `{ path, name, size }`, where `path` is the absolute written file path, `name` is the safe filename used, and `size` is the attachment size metadata.
- **Errors**: `INVALID_ARGUMENT` for missing arguments or invalid index; `NOT_FOUND` when the attachment index does not exist; `INVALID_INPUT` for an unsafe attachment filename; `API_ERROR` when the attachment has no raw bytes; `UNKNOWN` when path resolution, directory creation, or file writing fails; API failure codes.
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

Create an unsent [draft](../learn.md#guardrails) in the Drafts folder. Never sends. Optional `from_mailbox` routes the draft to a shared mailbox. No recipient allowlists are enforced; guardrails cover sending and confirmation.

- **Parameters**: `to: string` (required; recipients separated by `,` or `;`), `subject: string` (required), `body: string` (required), `cc?: string`, `bcc?: string`, `html?: boolean` (default `false`), `attachments?: string[]` (absolute paths to existing readable regular files), `from_mailbox?: string` (shared mailbox SMTP address).
- **Returns**: `{ ok, entry_id, to, cc, bcc, subject, drafts_folder: "Drafts" }`, where `to`, `cc`, and `bcc` are parsed recipient arrays.
- **Errors**: `INVALID_ARGUMENT` on missing or malformed fields, or unreadable/non-regular attachment files; API failure codes.
- **Learn**: [Guardrails](../learn.md#guardrails).

### send_draft

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("send_draft", map[string]any{ "entry_id": "<entry_id>", "from_mailbox": "shared@example.com", "confirm": true })
	_ = res
}
```

Send an existing [draft](../learn.md#guardrails), optionally from a shared mailbox. Requires `confirm=true`, then [`allow_send`](configuration.md#allow_send) enabled.

- **Parameters**: `entry_id: string` (required), `from_mailbox?: string` (shared mailbox SMTP address containing the draft), `confirm?: boolean` (default `false`).
- **Returns**: `{ ok, entry_id, sent: true }`.
- **Errors**: `CONFIRM_REQUIRED` when `confirm` is not `true`; `ALLOW_SEND_DISABLED` when confirmed but `allow_send` is disabled; `INVALID_ARGUMENT` on missing or malformed arguments; API failure codes.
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
- **Returns**: `{ ok, entry_id, sent }`, where `entry_id` is the reply draft's entry ID and `sent` is `true` when sent directly.
- **Errors**: `CONFIRM_REQUIRED` when `send` is `true` and `confirm` is not `true`; `ALLOW_SEND_DISABLED` when sending is confirmed but `allow_send` is disabled; `INVALID_ARGUMENT` on missing or malformed arguments; API failure codes.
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

- **Parameters**: `entry_id: string` (required), `folder: string` (required; destination folder name or ID), `confirm?: boolean` (default `false`).
- **Returns**: `{ ok, entry_id, destination_folder }`.
- **Errors**: `CONFIRM_REQUIRED` when `confirm` is not `true`; `INVALID_ARGUMENT` on missing or malformed arguments; API failure codes such as `NOT_FOUND` on an unknown folder or message.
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
- **Returns**: `{ ok, entry_id, is_read }`, where `is_read` is `true` unless `unread` is `true`.
- **Errors**: `CONFIRM_REQUIRED` when `confirm` is not `true`; `INVALID_ARGUMENT` on missing or malformed arguments; API failure codes.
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

- **Parameters**: `entry_id: string` (required), `flag_status?: "flagged" | "complete" | "notFlagged"` (default `"flagged"`), `confirm?: boolean` (default `false`).
- **Returns**: `{ ok, entry_id, flag_status }`.
- **Errors**: `INVALID_ARGUMENT` when `flag_status` is unknown (validated before confirmation) or arguments are malformed; `CONFIRM_REQUIRED` when `confirm` is not `true`; API failure codes.
- **Learn**: [Guardrails](../learn.md#guardrails).

### delete_mail

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("delete_mail", map[string]any{ "entry_id": "<entry_id>", "permanent": false, "confirm": true })
	_ = res
}
```

Delete a message by moving it to Deleted Items, or permanently when `permanent: true`. Requires `confirm=true`.

- **Parameters**: `entry_id: string` (required), `permanent?: boolean` (default `false`), `confirm?: boolean` (default `false`).
- **Returns**: `{ ok, entry_id, permanent }`.
- **Errors**: `CONFIRM_REQUIRED` when `confirm` is not `true`; `INVALID_ARGUMENT` on missing or malformed arguments; API failure codes such as `NOT_FOUND`.
- **Learn**: [Guardrails](../learn.md#guardrails).

### update_draft

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("update_draft", map[string]any{
		"entry_id":     "<entry_id>",
		"from_mailbox": "shared@example.com",
		"subject":      "Updated subject",
		"confirm":      true,
	})
	_ = res
}
```

Update an existing [draft](../learn.md#guardrails) in place. Patches only the supplied fields and requires at least one of `to`, `cc`, `bcc`, `subject`, or `body`. Optional `from_mailbox` targets a shared mailbox. Requires `confirm=true`.

- **Parameters**: `entry_id: string` (required), `from_mailbox?: string` (shared mailbox SMTP address), `to?: string`, `subject?: string`, `body?: string`, `cc?: string`, `bcc?: string`, `html?: boolean` (default `false`; applies to `body` content type when updating the body), `confirm?: boolean` (default `false`).
- **Returns**: `{ ok, entry_id, updated: true }`.
- **Errors**: `INVALID_ARGUMENT` when `entry_id` is missing, no updatable field is supplied, or arguments are malformed; `CONFIRM_REQUIRED` when `confirm` is not `true`; API failure codes such as `NOT_FOUND`.
- **Learn**: [Guardrails](../learn.md#guardrails).

### delete_draft

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("delete_draft", map[string]any{ "entry_id": "<entry_id>", "from_mailbox": "shared@example.com", "confirm": true })
	_ = res
}
```

Delete an existing [draft](../learn.md#guardrails). Optional `from_mailbox` targets a shared mailbox. Requires `confirm=true`.

- **Parameters**: `entry_id: string` (required), `from_mailbox?: string` (shared mailbox SMTP address), `confirm?: boolean` (default `false`).
- **Returns**: `{ ok, entry_id, deleted: true }`.
- **Errors**: `CONFIRM_REQUIRED` when `confirm` is not `true`; `INVALID_ARGUMENT` on missing or malformed arguments; API failure codes such as `NOT_FOUND`.
- **Learn**: [Guardrails](../learn.md#guardrails).

### forward_mail

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("forward_mail", map[string]any{ "entry_id": "<entry_id>", "to": "alice@example.com", "body": "FYI", "send": false })
	_ = res
}
```

Forward a message. By default creates a forward [draft](../learn.md#guardrails); `send: true` additionally requires `confirm=true` and [`allow_send`](configuration.md#allow_send) enabled.

- **Parameters**: `entry_id: string` (required), `to: string` (required; recipients separated by `,` or `;`), `body?: string` (optional comment included in the forward), `send?: boolean` (default `false`), `confirm?: boolean` (default `false`).
- **Returns**: `{ ok, entry_id, sent }`, where `entry_id` is the forward draft's entry ID and `sent` matches `send`.
- **Errors**: `INVALID_ARGUMENT` when `entry_id` or `to` is missing, `to` yields no recipients, or arguments are malformed; `CONFIRM_REQUIRED` when `send` is `true` and `confirm` is not `true`; `ALLOW_SEND_DISABLED` when sending is confirmed but `allow_send` is disabled; API failure codes.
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

List calendar events in a window around now, expanding recurrences. Optionally selects a calendar by name or ID. Read-only.

- **Parameters**: `days_ahead?: integer` (default `7`, range `0`–`365`), `days_back?: integer` (default `0`, range `0`–`365`), `limit?: integer` (default `50`, range `1`–`200`), `calendar?: string` (calendar name or ID; omitted uses the primary calendar).
- **Returns**: `{ count, events }`. Each event is `{ entry_id, subject, start, end, location, organizer, is_all_day, response_status }`. `count` is the number of events returned; there is no `truncated` field.
- **Errors**: `INVALID_ARGUMENT` for out-of-range or malformed arguments; `NOT_FOUND` when a named or ID-selected calendar cannot be resolved; API failure codes such as `AUTH_REQUIRED` or `AUTH_EXPIRED`.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### list_calendars

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("list_calendars", map[string]any{})
	_ = res
}
```

List calendars with their IDs, names, and default flags. Read-only.

- **Parameters**: none.
- **Returns**: `{ count, calendars }`, where each calendar is `{ id, name, is_default }`.
- **Errors**: API failure codes such as `AUTH_REQUIRED`, `AUTH_EXPIRED`, `ACCESS_DENIED`, `API_ERROR`, or `NETWORK_ERROR`.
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

- **Parameters**: `entry_id: string` (required), `max_body_bytes?: integer` (default `50000`, range `0`–`500000`; `0` disables truncation).
- **Returns**: `{ entry_id, subject, start, end, location, organizer, is_all_day, response_status, body, attendees }`, where `body` is plain text (HTML stripped) and each attendee is `{ name, address, response_status, type }` (defaults `response_status` to `"none"` and `type` to `"required"`).
- **Errors**: `INVALID_ARGUMENT` when `entry_id` is missing or arguments are malformed; API failure codes such as `NOT_FOUND` on an unknown ID.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### find_freeslots

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("find_freeslots", map[string]any{ "duration_minutes": 30, "days_ahead": 7, "limit": 10 })
	_ = res
}
```

Find free time slots on your primary calendar within the upcoming days.

- **Parameters**: `duration_minutes?: integer` (default `30`, range `5`–`480`), `days_ahead?: integer` (default `7`, range `1`–`90`), `limit?: integer` (default `10`, range `1`–`50`).
- **Returns**: `{ duration_minutes, days_ahead, slots }`, where `slots` is an array of `{ start, end }` time suggestions capped by `limit`.
- **Errors**: `INVALID_ARGUMENT` for out-of-range or malformed arguments; API failures propagate as their API failure codes such as `AUTH_REQUIRED`, `AUTH_EXPIRED`, `ACCESS_DENIED`, `API_ERROR`, `NETWORK_ERROR`, or `TIMEOUT`.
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

- **Parameters**: `attendees: string` (required; comma- or semicolon-separated attendee email addresses), `duration_minutes?: integer` (default `30`, range `5`–`480`), `days_ahead?: integer` (default `7`, range `1`–`90`), `limit?: integer` (default `10`, range `1`–`50`).
- **Returns**: `{ attendees, duration_minutes, days_ahead, slots }`, where `attendees` is the parsed attendee array and `slots` is an array of `{ start, end }` suggestions capped by `limit`.
- **Errors**: `INVALID_ARGUMENT` when `attendees` is missing or arguments are malformed; API failures propagate as their API failure codes such as `AUTH_REQUIRED`, `AUTH_EXPIRED`, `ACCESS_DENIED`, `API_ERROR`, `NETWORK_ERROR`, or `TIMEOUT`.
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

- **Parameters**: `subject: string` (required), `start: string` (required; ISO 8601, sent as UTC), `end: string` (required; ISO 8601, sent as UTC), `location?: string`, `body?: string`, `attendees?: string` (comma- or semicolon-separated attendee emails).
- **Returns**: `{ ok, entry_id }`.
- **Errors**: `INVALID_ARGUMENT` on missing or malformed arguments; API failure codes.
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
- **Returns**: `{ ok, entry_id, invites_sent: true }`.
- **Errors**: `CONFIRM_REQUIRED` when `confirm` is not `true`; `ALLOW_SEND_DISABLED` when confirmed but `allow_send` is disabled; `INVALID_ARGUMENT` on missing or malformed arguments; API failure codes.
- **Learn**: [Guardrails](../learn.md#guardrails).

### respond_meeting

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("respond_meeting", map[string]any{ "entry_id": "<entry_id>", "response": "accept", "send_response": true, "confirm": true })
	_ = res
}
```

Respond to a meeting invitation (`accept`, `decline`, or `tentative`). Requires `confirm=true`; when `send_response` is `true` (the default), sending the response email also requires [`allow_send`](configuration.md#allow_send). With `send_response: false`, no send switch is needed.

- **Parameters**: `entry_id: string` (required), `response: "accept" | "decline" | "tentative"` (required; validated at runtime), `send_response?: boolean` (default `true`), `comment?: string`, `confirm?: boolean` (default `false`).
- **Returns**: `{ ok, entry_id, response }`, where `response` is the normalized `"accept"`, `"decline"`, or `"tentative"` value.
- **Errors**: `INVALID_ARGUMENT` when `response` is missing or not one of the allowed values, or arguments are malformed (validated before confirmation); `CONFIRM_REQUIRED` when `confirm` is not `true`; `ALLOW_SEND_DISABLED` when `send_response` is `true`, confirmed, and `allow_send` is disabled; API failure codes.
- **Learn**: [Guardrails](../learn.md#guardrails).

### update_event

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("update_event", map[string]any{ "entry_id": "<entry_id>", "subject": "Updated title", "location": "Room 2", "confirm": true })
	_ = res
}
```

Update fields of an existing calendar event. Requires at least one of `subject`, `start`, `end`, `location`, `body`, or `attendees`, and requires `confirm=true` and [`allow_send`](configuration.md#allow_send) enabled. Only supplied fields are patched.

- **Parameters**: `entry_id: string` (required), `subject?: string`, `start?: string` (ISO 8601, sent as UTC), `end?: string` (ISO 8601, sent as UTC), `location?: string`, `body?: string`, `attendees?: string` (comma- or semicolon-separated attendee emails), `confirm?: boolean` (default `false`).
- **Returns**: `{ ok, entry_id, updated: true }`.
- **Errors**: `INVALID_ARGUMENT` when `entry_id` is missing, no updatable field is supplied, or arguments are malformed; `CONFIRM_REQUIRED` when `confirm` is not `true`; `ALLOW_SEND_DISABLED` when confirmed but `allow_send` is disabled; API failure codes such as `NOT_FOUND`.
- **Learn**: [Guardrails](../learn.md#guardrails).

### delete_event

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("delete_event", map[string]any{ "entry_id": "<entry_id>", "confirm": true })
	_ = res
}
```

Delete a calendar event. Requires `confirm=true` and [`allow_send`](configuration.md#allow_send) enabled because deleting a meeting can notify attendees.

- **Parameters**: `entry_id: string` (required), `confirm?: boolean` (default `false`).
- **Returns**: `{ ok, entry_id, deleted: true }`.
- **Errors**: `CONFIRM_REQUIRED` when `confirm` is not `true`; `ALLOW_SEND_DISABLED` when confirmed but `allow_send` is disabled; `INVALID_ARGUMENT` on missing or malformed arguments; API failure codes such as `NOT_FOUND`.
- **Learn**: [Guardrails](../learn.md#guardrails).

### cancel_event

```go
import "github.com/t128n/msoutlook-mcp/internal/tools"

func useTool(registry *tools.ToolRegistry) {
	res := registry.Call("cancel_event", map[string]any{ "entry_id": "<entry_id>", "comment": "Schedule changed", "confirm": true })
	_ = res
}
```

Cancel a calendar event and notify attendees. Requires `confirm=true` and [`allow_send`](configuration.md#allow_send) enabled.

- **Parameters**: `entry_id: string` (required), `comment?: string` (optional cancellation comment), `confirm?: boolean` (default `false`).
- **Returns**: `{ ok, entry_id, cancelled: true }`.
- **Errors**: `CONFIRM_REQUIRED` when `confirm` is not `true`; `ALLOW_SEND_DISABLED` when confirmed but `allow_send` is disabled; `INVALID_ARGUMENT` on missing or malformed arguments; API failure codes such as `NOT_FOUND`.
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
- **Returns**: An array of rule objects `{ id, display_name, sequence, is_enabled, conditions?, actions? }` directly as `data` (not wrapped in an object).
- **Errors**: API failure codes such as `AUTH_REQUIRED` or `AUTH_EXPIRED`.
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

Create an inbox rule. Requires `confirm=true`. Only confirmation is enforced; there is no allowlist or forward-specific send gate.

- **Parameters**: `name: string` (required), `sequence?: integer` (default `1`, range `1`–`100`), `conditions: object` (required; JSON matching Graph RulePredicates), `actions: object` (required; JSON matching Graph RuleActions), `confirm?: boolean` (default `false`).
- **Returns**: `{ ok, id }`, where `id` is the created rule ID.
- **Errors**: `CONFIRM_REQUIRED` when `confirm` is not `true`; `INVALID_ARGUMENT` when `name` or `sequence` is missing/malformed or arguments have wrong types; API failure codes.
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

- **Parameters**: `rule_id: string` (required), `enabled: boolean` (required by schema; omitted defaults to `true`), `confirm?: boolean` (default `false`).
- **Returns**: `{ ok, rule_id, enabled }`.
- **Errors**: `CONFIRM_REQUIRED` when `confirm` is not `true`; `INVALID_ARGUMENT` on missing or malformed arguments; API failure codes.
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
- **Returns**: `{ ok, rule_id, deleted: true }`.
- **Errors**: `CONFIRM_REQUIRED` when `confirm` is not `true`; `INVALID_ARGUMENT` on missing or malformed arguments; API failure codes such as `NOT_FOUND`.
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

- **Parameters**: `query: string` (required), `limit?: integer` (default `20`, range `1`–`100`).
- **Returns**: `{ query, count, contacts }`, where each contact is `{ entry_id, name, email, job_title, department, company_name, mobile_phone }`.
- **Errors**: `INVALID_ARGUMENT` when `query` is empty or arguments are malformed; API failure codes such as `AUTH_REQUIRED` or `AUTH_EXPIRED`.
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
- **Returns**: Contact object `{ entry_id, name, email, job_title, department, company_name, mobile_phone }` (`mobile_phone` is omitted on the people-directory fallback).
- **Errors**: `INVALID_ARGUMENT` when `entry_id` is missing or malformed; API failure codes such as `NOT_FOUND`.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).
