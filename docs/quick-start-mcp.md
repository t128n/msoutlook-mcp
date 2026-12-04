# Quick start: MCP server

Run one-command setup to auto-create `config.json`, sign in once through your browser, and connect your Model Context Protocol (MCP) client to `msoutlook-mcp`.

This guide assumes no prior reading.

## 1. Run setup

Run `msoutlook-mcp setup` to create a default `config.json` with sending disabled. It signs you in through Chrome or Edge if needed and prints the MCP client snippet:

```bash
npx -y msoutlook-mcp@latest setup
```

<details>
<summary>Alternative: add the MCP server manually</summary>

You can also add the server to your MCP client first and ask your assistant to call [`outlook_login`](reference/tools.md#outlook_login). The server creates `config.json` on first run.

</details>

## 2. Add the server to your MCP client

Copy the printed JSON snippet into your MCP client configuration (such as Claude Desktop, Cursor, or Windsurf):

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

## 3. Verify your identity and read mail

Call [`whoami`](reference/tools.md#whoami) to confirm your account, then call [`list_mail`](reference/tools.md#list_mail) to fetch recent messages.

```json
{
  "limit": 5
}
```

## Complete configuration

Use this MCP client configuration with events disabled:

```json
{
  "mcpServers": {
    "msoutlook": {
      "command": "npx",
      "args": ["-y", "msoutlook-mcp@latest"],
      "env": {
        "OUTLOOK_EVENTS": "0"
      }
    }
  }
}
```

See [Learn](learn.md) for how [sessions](learn.md#session-and-tokens), [guardrails](learn.md#guardrails), and [MCP events](learn.md#mcp-events) work.
