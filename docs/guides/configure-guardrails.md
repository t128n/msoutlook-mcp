# Configure sending guardrails

Enable controlled email sending using `config.json` and `confirm=true` on send tools.

This guide assumes you understand [Guardrails](../learn.md#guardrails) and [Tools and modes](../learn.md#tools-and-modes).

## 1. Locate `config.json`

`msoutlook-mcp` creates `config.json` with safe defaults (`allow_send: false`) on first run. On Windows, it reads `%LOCALAPPDATA%\msoutlook-mcp\config.json`. Elsewhere, it reads `$XDG_CONFIG_HOME/msoutlook-mcp/config.json` or `~/.config/msoutlook-mcp/config.json`, or [`MSOUTLOOK_MCP_HOME`](../reference/configuration.md#msoutlook_mcp_home) when set.

## 2. Set the send switch

Set [`allow_send`](../reference/configuration.md#allow_send) to `true` to allow sending messages and meeting invitations, including direct replies, forwards, meeting responses, event updates/deletions, and event cancellations. Alternatively, confirm changing the send switch in place by calling [`set_allow_send`](../reference/tools.md#set_allow_send) with `enabled: true` and `confirm=true`.

```json
{
  "version": 1,
  "allow_send": true
}
```

## 3. Verify the active policy

Call [`guardrails_status`](../reference/tools.md#guardrails_status) to inspect the loaded policy without restarting the [Model Context Protocol (MCP) server](../learn.md#tools-and-modes).

```bash
msoutlook guardrails_status
```

## 4. Test draft and send behavior

Create a [draft](../learn.md#guardrails) with [`create_draft`](../reference/tools.md#create_draft), then send it with [`send_draft`](../reference/tools.md#send_draft) and `confirm=true`.

```bash
msoutlook create_draft --to alice@example.com --subject "Status" --body "Ready"
msoutlook send_draft --entry_id "entry_id" --confirm true
```

## Complete configuration

Use this `config.json` file to enable sending:

```json
{
  "version": 1,
  "allow_send": true
}
```
