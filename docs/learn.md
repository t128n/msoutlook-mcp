# Learn

`msoutlook-mcp` connects AI assistants and shell scripts to Microsoft Outlook without Azure app registration, Graph admin consent, or classic desktop COM.

## Why msoutlook-mcp

Automating Microsoft Outlook usually hits one of two walls. Registering an Azure AD application requires tenant admin consent, and Windows COM automation locks you to classic desktop Outlook on Windows.

`msoutlook-mcp` bridges that gap. It signs in through a standard browser flow, extracts your user session credentials, and calls Microsoft Graph and Exchange REST directly on macOS, Linux, and Windows.

<details>
<summary>Aside: supported Outlook accounts and platforms</summary>

`msoutlook-mcp` works with Microsoft 365 work or school accounts and personal Outlook.com accounts on Node.js 20+. It launches Google Chrome on macOS and Linux, or Microsoft Edge on Windows, unless [`OUTLOOK_BROWSER`](reference/configuration.md#outlook_browser) overrides the choice.

</details>

This opens the path to [sessions and tokens](#session-and-tokens), which power every [tool](#tools-and-modes).

## Session and tokens

Opening a browser window for every email or calendar request is slow and breaks headless automation. Re-entering credentials on every run also interrupts background workflows.

A **session** solves this by persisting your browser cookies and MSAL cache entries under `~/.outlook-mcp-server/` with AES-256-GCM encryption. When you call [`outlook_login`](reference/tools.md#outlook_login), the server extracts short-lived OAuth2 **tokens** (the Outlook service token, the Microsoft Graph token, and the Substrate token) from that session. Routine calls run over HTTP without launching a browser. Expiring tokens refresh over HTTP against `login.microsoftonline.com`, falling back to headless browser SSO only when needed.

```ts
import { extractGraphToken, extractOutlookServiceToken } from '../src/auth/token-extractor.js';
import { hasSessionState } from '../src/auth/session-store.js';

const ready = hasSessionState();
const outlook = extractOutlookServiceToken();
const graph = extractGraphToken();
```

<details>
<summary>Aside: overriding the storage directory</summary>

Set [`MSOUTLOOK_MCP_HOME`](reference/configuration.md#msoutlook_mcp_home) to redirect config and state files to a custom directory. Tests use this variable to isolate session state.

</details>

A valid [session](#session-and-tokens) unlocks both execution modes and the shared [tool](#tools-and-modes) registry.

## Tools and modes

Assistants speak Model Context Protocol (MCP) over stdio, while shell scripts and terminal users invoke commands directly. Maintaining separate implementations for each transport would cause drift.

`msoutlook-mcp` exposes one **tool** registry across two modes:

- **MCP server**: `msoutlook-mcp` runs over stdio, exposes 29 tools, serves the [`outlook://status`](reference/configuration.md#outlook-status) resource, and retries once after refreshing expired tokens.
- **CLI**: `msoutlook` parses `--key value` flags and calls the exact same tool registry.

```ts
import { createTools } from '../src/tools/index.js';
import { Guardrails } from '../src/config/guardrails.js';
import { appPaths } from '../src/config/paths.js';

const paths = appPaths();
const registry = createTools({
  guardrails: Guardrails.fromPaths(paths),
  paths,
  version: '0.3.1',
  now: () => new Date(),
});
const names = registry.list().map((entry) => entry.name);
```

A single registry means every operation behaves identically in both modes, governed by [guardrails](#guardrails).

## Guardrails

An autonomous assistant with write access to your mailbox can send messages to wrong recipients or alter rules without review. Relying on prompt instructions alone cannot enforce safety.

A **guardrail** enforces safety in code before any outgoing or destructive action runs:

- **Draft first**: [`create_draft`](reference/tools.md#create_draft) and [`create_event_draft`](reference/tools.md#create_event_draft) save a **draft** without sending.
- **Send switch**: [`allow_send`](reference/configuration.md#allow_send) defaults to `false`, blocking [`send_draft`](reference/tools.md#send_draft), [`send_event_invites`](reference/tools.md#send_event_invites), direct [`reply_mail`](reference/tools.md#reply_mail), and [`respond_meeting`](reference/tools.md#respond_meeting) responses.
- **Allowlist**: [`allowed_recipients`](reference/configuration.md#allowed_recipients) restricts `To`, `Cc`, and `Bcc` addresses, checked at draft creation and re-checked at send time.
- **Confirmation flag**: State-changing tools such as [`move_mail`](reference/tools.md#move_mail), [`mark_read`](reference/tools.md#mark_read), [`flag_mail`](reference/tools.md#flag_mail), [`create_rule`](reference/tools.md#create_rule), [`toggle_rule`](reference/tools.md#toggle_rule), and [`delete_rule`](reference/tools.md#delete_rule) require `confirm=true`.

```ts
import { Guardrails } from '../src/config/guardrails.js';
import { DEFAULT_CONFIG } from '../src/config/config.js';

const guardrails = new Guardrails({
  ...DEFAULT_CONFIG,
  allow_send: false,
  allowed_recipients: ['example.com'],
});
const canSend = guardrails.canSend();
const recipientCheck = guardrails.checkRecipients(['alice@example.com']);
```

<details>
<summary>Aside: shared mailboxes and disk-time checks</summary>

`Guardrails` reads `config.json` from disk on every check, so edits to [`allow_send`](reference/configuration.md#allow_send) or [`allowed_recipients`](reference/configuration.md#allowed_recipients) take effect without restarting the server. Sending on behalf of another address via `from_mailbox` requires that address in [`shared_mailboxes`](reference/configuration.md#shared_mailboxes).

</details>

With writes protected, large mailboxes still need reliable [pagination and cursors](#pagination-and-cursors).

## Pagination and cursors

Mailboxes hold thousands of messages. Returning every message in one response exceeds context limits, while integer offsets skip or duplicate items when new mail arrives.

[`list_mail`](reference/tools.md#list_mail) and [`search_mail`](reference/tools.md#search_mail) solve this with an opaque **cursor** and explicit truncation metadata. When a page hits `limit`, the response sets `truncated: true` and returns `next_cursor`. Passing that `next_cursor` back with the same query continues from the exact boundary without gaps or duplicates.

```ts
import { createTools } from '../src/tools/index.js';
import { Guardrails } from '../src/config/guardrails.js';
import { DEFAULT_CONFIG } from '../src/config/config.js';
import { appPaths } from '../src/config/paths.js';

const registry = createTools({
  guardrails: new Guardrails(DEFAULT_CONFIG),
  paths: appPaths(),
  version: '0.3.1',
  now: () => new Date(),
});
const hasListMail = registry.has('list_mail');
```

See the [Paginate mail guide](guides/paginate-mail.md) for the step-by-step paging loop.

## MCP events

Polling [`list_mail`](reference/tools.md#list_mail) repeatedly wastes requests and forces clients to track timestamps by hand.

An **MCP event** moves that work into the server under SEP-3415 (`io.modelcontextprotocol/events`). When [`OUTLOOK_EVENTS`](reference/configuration.md#outlook_events) is enabled, the server advertises `events/list`, `events/poll`, and `events/stream` and emits [`outlook.mail.new`](reference/configuration.md#outlook-mail-new) occurrences with an incremental cursor.

```ts
import { resolveEventsConfig } from '../src/events/config.js';

const eventsConfig = resolveEventsConfig({
  OUTLOOK_EVENTS: '1',
  OUTLOOK_EVENTS_INTERVAL_MS: '30000',
});
```

<details>
<summary>Aside: interval clamping</summary>

[`OUTLOOK_EVENTS_INTERVAL_MS`](reference/configuration.md#outlook_events_interval_ms) defaults to `30000` ms and is clamped between `10000` ms (10 seconds) and `900000` ms (15 minutes).

</details>

See the [Enable MCP Events guide](guides/enable-mcp-events.md) to configure your client for notifications.
