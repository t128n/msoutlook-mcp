# Microsoft Outlook MCP Server & CLI

Microsoft Outlook MCP Server using standard user sign-in flows and Microsoft Graph API.

> ### No Azure app registration, Graph admin consent, or classic desktop Outlook required.
> Works on macOS, Linux, and Windows with New Outlook or Web-only accounts.

Search and read emails, draft and send messages, manage calendar events, check free/busy slots, look up contacts, and automate inbox rules.

---

## Why msoutlook-mcp?

- **Zero Admin Setup**: Calls Microsoft Graph and Substrate directly using user session tokens extracted during standard browser login.
- **Cross-Platform**: Runs on Windows, macOS, and Linux (no COM or Win32 desktop client dependencies).
- **Safety Guardrails**: Drafts first, sending disabled by default (`allow_send: false` in auto-created `config.json`), and send/destructive actions require `confirm=true`.
- **Fast & Silent**: Browser is only opened for initial interactive login; routine operations and token refreshes occur headless over HTTP.
- **MCP Events**: Real-time push/poll notifications (`outlook.mail.new`) conforming to SEP-3415 (`OUTLOOK_EVENTS=1`).
- **Full CLI Parity**: Includes standalone `msoutlook` CLI for scripts and direct terminal interaction.

---

## Quick Start

### Prerequisites

- Node.js 20+
- Microsoft account with Outlook access
- Google Chrome or Microsoft Edge installed

### One-Command Setup

Run `setup` to auto-create `config.json` with safe defaults, complete browser sign-in, and print the copy-paste MCP client snippet:

```bash
npx -y msoutlook-mcp@latest setup
```

### Configure your MCP Client

Add the printed snippet to your MCP client configuration (e.g., OpenCode, Claude Desktop, Cursor):

```json
{
  "mcpServers": {
    "msoutlook": {
      "command": "npx",
      "args": ["-y", "msoutlook-mcp@latest"]
    }
  }
}
```

`config.json` is auto-created on first run with `allow_send: false`. If you skipped `setup`, ask your assistant to call `outlook_login` once to complete Microsoft sign-in in the browser.

---

## How It Works

1. `outlook_login` launches a system browser context (Edge on Windows, Chrome on macOS/Linux) to `https://outlook.cloud.microsoft/mail/`.
2. Session cookies and MSAL cache entries are extracted, decrypted (MSAL v4+), and securely stored in `~/.outlook-mcp-server/` with AES-256-GCM encryption.
3. Routine operations call Microsoft Graph REST endpoints (`https://graph.microsoft.com/v1.0/`) using the first-party Bearer token.
4. Expiring tokens refresh automatically over HTTP via Azure AD OAuth2 token endpoint (`login.microsoftonline.com`), falling back to headless browser SSO if needed.

---

## CLI Usage

The package installs both `msoutlook-mcp` (the MCP server) and `msoutlook` (the standalone CLI).

```bash
# One-command setup (auto-creates config.json, signs in, prints MCP config)
msoutlook setup

# Check status and sign in
msoutlook status
msoutlook login

# List and read mail
msoutlook list_mail --limit 5
msoutlook read_mail "<entry_id>"
msoutlook search_mail "quarterly report"

# Calendar & free slots
msoutlook list_events --days_ahead 7
msoutlook find_freeslots --duration_minutes 30

# Contacts & Rules
msoutlook search_contacts "Sarah"
msoutlook list_rules
```

---

## Available Tools

### Mail Read & Search
- `list_folders`: Explore mailbox folder tree.
- `list_mail`: List recent mail summaries from Inbox or specific folder.
- `read_mail`: Read full email body, headers, and attachments (metadata or base64).
- `search_mail`: Search mail across folders using keywords.
- `download_attachment`: Save email attachment to local disk.

### Mail Write & Actions
- `create_draft`: Create draft in Drafts folder.
- `send_draft`: Send existing draft (`confirm=true` and `allow_send: true` required).
- `reply_mail`: Reply or reply-all to an email.
- `move_mail`: Move message to another folder (`confirm=true`).
- `mark_read`: Mark message as read or unread (`confirm=true`).
- `flag_mail`: Set flag status on message (`confirm=true`).

### Calendar
- `list_events`: List calendar events in a window (recurrences expanded).
- `read_event`: Get full event details, attendees, and body.
- `find_freeslots`: Find free time slots on primary calendar.
- `find_freeslots_multi`: Find overlapping free slots for multiple attendees.
- `create_event_draft`: Create a draft calendar event.
- `send_event_invites`: Send meeting invitations (`confirm=true`).
- `respond_meeting`: Accept, decline, or tentatively accept an invitation (`confirm=true`).

### Contacts & Rules
- `search_contacts`: Search contacts by name or email.
- `get_contact_details`: Retrieve contact details by ID.
- `list_rules`: List inbox rules.
- `create_rule`: Create an inbox rule (`confirm=true`).
- `toggle_rule`: Enable/disable an inbox rule (`confirm=true`).
- `delete_rule`: Delete an inbox rule (`confirm=true`).

### Session & Health
- `whoami`: Get authenticated user profile and unread counts.
- `health_check`: Inspect token validity, session state, and guardrails.
- `guardrails_status`: View current send permissions (`allow_send`).
- `outlook_login`: Trigger browser sign-in.
- `outlook_status`: Check authentication state.

---

## MCP Events (Opt-In)

Set `OUTLOOK_EVENTS=1` to enable real-time event notifications under SEP-3415 (`io.modelcontextprotocol/events`):
- `outlook.mail.new`: Emitted when new mail arrives in the inbox.
- Polling interval configured via `OUTLOOK_EVENTS_INTERVAL_MS` (default: 30000ms).

---

## Documentation

- **Quick Starts**: [MCP server](docs/quick-start-mcp.md) | [CLI](docs/quick-start-cli.md)
- **Learn**: [Concepts and architecture](docs/learn.md) | [Glossary](GLOSSARY.md)
- **Guides**: [Configure guardrails](docs/guides/configure-guardrails.md) | [Enable MCP Events](docs/guides/enable-mcp-events.md) | [Paginate mail](docs/guides/paginate-mail.md)
- **Reference**: [Tools](docs/reference/tools.md) | [Configuration, env, resources, and events](docs/reference/configuration.md)

---

## Development

```bash
git clone https://github.com/t128n/msoutlook-mcp.git
cd msoutlook-mcp
npm install
npm test
npm run build
```

---

## License

MIT
