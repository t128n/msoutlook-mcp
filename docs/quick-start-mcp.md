# Quick start: MCP server

Connect an MCP client to `msoutlook-mcp`, sign in once through your browser, and read your Outlook inbox.

This quick start assumes no prior reading.

## 1. Add the server to your MCP client

Add the `outlook` entry to your MCP client configuration (such as Claude Desktop, Cursor, or OpenCode).

```json
{
  "mcpServers": {
    "outlook": {
      "command": "npx",
      "args": ["-y", "msoutlook-mcp@latest"]
    }
  }
}
```

## 2. Sign in through the browser

Ask your assistant to call [`outlook_login`](reference/tools.md#outlook_login). The [MCP server](learn.md#tools-and-modes) opens Chrome or Edge to `https://outlook.cloud.microsoft/mail/` and saves an encrypted [session](learn.md#session-and-tokens).

```json
{
  "force": false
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

```json
{
  "mcpServers": {
    "outlook": {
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
