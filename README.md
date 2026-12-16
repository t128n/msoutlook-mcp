# Microsoft Outlook MCP Server & CLI

This Model Context Protocol (MCP) server and CLI connects AI assistants and scripts to Microsoft Outlook using standard user sign-in flows and the Microsoft Graph API.

> ### No Azure app registration, Graph admin consent, or classic desktop Outlook required.
> Works on macOS, Linux, and Windows with New Outlook or Web-only accounts.

Search and read emails, draft and send messages, manage calendar events, check free/busy slots, look up contacts, and automate inbox rules.

---

## Why msoutlook-mcp?

- **Zero Admin Setup**: Calls Microsoft Graph and Substrate directly using user session tokens extracted during standard browser login.
- **Cross-Platform**: Runs on Windows, macOS, and Linux (no COM or Win32 desktop client dependencies).
- **Safety Guardrails**: Drafts first, sending disabled by default (`allow_send: false` in auto-created `config.json`), and send/destructive actions require `confirm=true`.
- **Fast & Silent**: `msoutlook-mcp` opens a browser only for initial interactive login; routine operations and token refreshes run headless over HTTP.
- **MCP Events**: Real-time push/poll notifications (`outlook.mail.new`) conforming to SEP-3415 (`OUTLOOK_EVENTS=1`).
- **Full CLI Parity**: Includes standalone `msoutlook` CLI for scripts and direct terminal interaction.

---

## Quick start

Install the server, sign in once through your browser, and connect your MCP client.

### Prerequisites

Before you begin, make sure you have:

- [mise](https://mise.jdx.dev/) installed
- Microsoft account with Outlook access
- Google Chrome or Microsoft Edge installed

### One-command setup

Install the latest GitHub release and run `setup` to auto-create `config.json` with safe defaults, complete browser sign-in, and print the copy-paste MCP client snippet:

```bash
mise use -g github:t128n/msoutlook-mcp
msoutlook-mcp setup
```

### Configure your MCP client

Add the printed snippet to your MCP client configuration (such as OpenCode, Claude Desktop, or Cursor):

```json
{
  "mcpServers": {
    "msoutlook": {
      "command": "msoutlook-mcp"
    }
  }
}
```

The server creates `config.json` on first run with `allow_send: false`. If you skipped `setup`, ask your assistant to call `outlook_login` once to complete Microsoft sign-in in the browser.

---

## How it works

1. `outlook_login` launches a visible system browser context (Edge on Windows, Chrome on macOS/Linux, with other pre-installed Chrome, Edge, or Chromium browsers as fallback) to `https://outlook.cloud.microsoft/mail/`.
2. The server extracts, decrypts (MSAL v4+), and stores session cookies and Microsoft Authentication Library (MSAL) cache entries in `$XDG_STATE_HOME/msoutlook-mcp` (`~/.local/state/msoutlook-mcp` by default on macOS and Linux, `%LOCALAPPDATA%\msoutlook-mcp` on Windows, or `MSOUTLOOK_MCP_HOME`) with AES-256-GCM encryption.
3. Routine operations call Microsoft Graph REST endpoints (`https://graph.microsoft.com/v1.0/`) using the first-party Bearer token.
4. Expiring tokens refresh automatically over HTTP via Azure AD OAuth2 token endpoint (`login.microsoftonline.com`), falling back to headless browser SSO if needed.

---

## CLI usage

The repository also ships a standalone `msoutlook` CLI. From a source checkout (see [Development](#development)), run it with `go run ./cmd/msoutlook`:

```bash
# One-command setup (auto-creates config.json, signs in, prints MCP config)
go run ./cmd/msoutlook setup

# Check status and sign in
go run ./cmd/msoutlook status
go run ./cmd/msoutlook login

# List and read mail
go run ./cmd/msoutlook list_mail --limit 5
go run ./cmd/msoutlook read_mail "entry_id"
go run ./cmd/msoutlook search_mail "quarterly report"

# Calendar & free slots
go run ./cmd/msoutlook list_events --days_ahead 7
go run ./cmd/msoutlook find_freeslots --duration_minutes 30

# Contacts & Rules
go run ./cmd/msoutlook search_contacts "Sarah"
go run ./cmd/msoutlook list_rules
```

---

## Available tools

### Mail read and search
- `list_folders`: Explore the nested mailbox folder tree (`max_depth` up to 6, optional shared mailbox)
- `list_mail`: List recent mail summaries from Inbox or a specific folder with cursor pagination
- `read_mail`: Read full email body, headers, and attachments (metadata or base64)
- `search_mail`: Search mail across folders or within one folder using keywords
- `download_attachment`: Save email attachment to local disk

### Mail write and actions
- `create_draft`: Create draft in Drafts folder (optional shared mailbox sender)
- `send_draft`: Send existing draft (`confirm=true` and `allow_send: true` required; supports shared mailbox drafts)
- `reply_mail`: Reply or reply-all to an email (sends only with `send=true`, `confirm=true`, and `allow_send: true`)
- `move_mail`: Move message to another folder (`confirm=true`)
- `mark_read`: Mark message as read or unread (`confirm=true`)
- `flag_mail`: Set flag status on message (`confirm=true`)
- `delete_mail`: Move a message to Deleted Items or delete permanently (`confirm=true`)
- `update_draft`: Update fields of an existing draft (`confirm=true`; supports shared mailbox drafts)
- `delete_draft`: Delete an existing draft (`confirm=true`; supports shared mailbox drafts)
- `forward_mail`: Forward a message to a draft, or send with `send=true` (`confirm=true` and `allow_send: true`)

### Calendar
- `list_events`: List calendar events in a window (recurrences expanded; optional calendar name or ID)
- `list_calendars`: List calendars with IDs, names, and default flags
- `read_event`: Get full event details, attendees, and body
- `find_freeslots`: Find free time slots on primary calendar
- `find_freeslots_multi`: Find overlapping free slots for multiple attendees
- `create_event_draft`: Create a draft calendar event
- `send_event_invites`: Send meeting invitations (`confirm=true` and `allow_send: true`)
- `respond_meeting`: Accept, decline, or tentatively accept an invitation (`confirm=true`; sending a response needs `allow_send: true`)
- `update_event`: Update fields of an existing event (`confirm=true`, `allow_send`)
- `delete_event`: Delete a calendar event (`confirm=true`, `allow_send`)
- `cancel_event`: Cancel an event and notify attendees (`confirm=true` and `allow_send: true`)

### Contacts and rules
- `search_contacts`: Search contacts by name or email
- `get_contact_details`: Retrieve contact details by ID
- `list_rules`: List inbox rules
- `create_rule`: Create an inbox rule (`confirm=true`)
- `toggle_rule`: Enable/disable an inbox rule (`confirm=true`)
- `delete_rule`: Delete an inbox rule (`confirm=true`)

### Session and health
- `whoami`: Get authenticated user profile and unread counts
- `health_check`: Inspect token validity, session state, and guardrails
- `guardrails_status`: View current send permissions (`allow_send`)
- `set_allow_send`: Enable or disable `allow_send` in `config.json` (`confirm=true`)
- `outlook_login`: Trigger browser sign-in
- `outlook_status`: Check authentication state

---

## MCP events (opt-in)

Set `OUTLOOK_EVENTS=1` to enable real-time event notifications under SEP-3415 (`io.modelcontextprotocol/events`):
- `outlook.mail.new`: Emitted when new mail arrives in the inbox
- Polling interval configured via `OUTLOOK_EVENTS_INTERVAL_MS` (default: `30000 ms`)

---

## Documentation

- **Quick starts**: [MCP server](docs/quick-start-mcp.md) | [CLI](docs/quick-start-cli.md)
- **Learn**: [Concepts and architecture](docs/learn.md) | [Glossary](GLOSSARY.md)
- **Guides**: [Configure guardrails](docs/guides/configure-guardrails.md) | [Enable MCP Events](docs/guides/enable-mcp-events.md) | [Paginate mail](docs/guides/paginate-mail.md)
- **Reference**: [Tools](docs/reference/tools.md) | [Configuration, env, resources, and events](docs/reference/configuration.md)

---

## Development

Clone the repository and run the test suite and build locally:

```bash
git clone https://github.com/t128n/msoutlook-mcp.git
cd msoutlook-mcp
go test ./...
go vet ./...
go build ./...
go run ./cmd/docs-check
```

---

## License

MIT
