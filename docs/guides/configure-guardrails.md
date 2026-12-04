# Configure sending and recipient allowlists

Enable controlled email sending and restrict outgoing recipients using `config.json`.

This guide assumes you understand [Guardrails](../learn.md#guardrails) and [Tools and modes](../learn.md#tools-and-modes).

## 1. Locate `config.json`

`msoutlook-mcp` reads `config.json` from the OS configuration directory (`%LOCALAPPDATA%\msoutlook-mcp\config.json` on Windows, `$XDG_CONFIG_HOME/msoutlook-mcp/config.json` or `~/.config/msoutlook-mcp/config.json` elsewhere), or from [`MSOUTLOOK_MCP_HOME`](../reference/configuration.md#msoutlook_mcp_home) when set.

## 2. Set the send switch and allowlist

Set [`allow_send`](../reference/configuration.md#allow_send) to `true` and list permitted recipients in [`allowed_recipients`](../reference/configuration.md#allowed_recipients).

```json
{
  "version": 1,
  "allow_send": true,
  "allowed_recipients": [
    "example.com",
    "*@partner.example.net",
    "alice@external.org"
  ]
}
```

## 3. Verify the active policy

Call [`guardrails_status`](../reference/tools.md#guardrails_status) to inspect the loaded policy without restarting the [MCP server](../learn.md#tools-and-modes).

```bash
msoutlook guardrails_status
```

## 4. Test draft and send behavior

Create a [draft](../learn.md#guardrails) with [`create_draft`](../reference/tools.md#create_draft), then send it with [`send_draft`](../reference/tools.md#send_draft) and `confirm=true`.

```bash
msoutlook create_draft --to alice@example.com --subject "Status" --body "Ready"
msoutlook send_draft --entry_id "<entry_id>" --confirm true
```

## Complete configuration

```json
{
  "version": 1,
  "port": 28471,
  "allow_send": true,
  "allowed_recipients": [
    "example.com",
    "*@partner.example.net",
    "alice@external.org"
  ],
  "shared_mailboxes": [],
  "auto_launch_outlook": false,
  "start_outlook_at_logon": true,
  "poll_interval_ms": 30000,
  "event_folders": ["inbox"],
  "log_level": "info"
}
```
