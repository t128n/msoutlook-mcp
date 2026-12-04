# Enable real-time mail notifications with MCP Events

Turn on SEP-3415 (`io.modelcontextprotocol/events`) notifications so your MCP client receives [`outlook.mail.new`](../reference/configuration.md#outlook-mail-new) events.

This guide assumes you understand [MCP events](../learn.md#mcp-events) and [Sessions and tokens](../learn.md#session-and-tokens).

## 1. Set the environment variables

Set [`OUTLOOK_EVENTS`](../reference/configuration.md#outlook_events) to `1` and optionally set [`OUTLOOK_EVENTS_INTERVAL_MS`](../reference/configuration.md#outlook_events_interval_ms) in your MCP client configuration.

```json
{
  "mcpServers": {
    "outlook": {
      "command": "npx",
      "args": ["-y", "msoutlook-mcp@latest"],
      "env": {
        "OUTLOOK_EVENTS": "1",
        "OUTLOOK_EVENTS_INTERVAL_MS": "30000"
      }
    }
  }
}
```

## 2. Verify the server capability

Restart your MCP client. The [MCP server](../learn.md#tools-and-modes) advertises `capabilities.extensions["io.modelcontextprotocol/events"]` and registers `events/list`, `events/poll`, and `events/stream`.

## 3. Poll or stream events

Call `events/poll` with the [`outlook.mail.new`](../reference/configuration.md#outlook-mail-new) event name and pass the returned `cursor` on each subsequent poll.

```json
{
  "name": "outlook.mail.new",
  "arguments": {
    "folder": "inbox"
  },
  "cursor": null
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
        "OUTLOOK_EVENTS": "1",
        "OUTLOOK_EVENTS_INTERVAL_MS": "30000"
      }
    }
  }
}
```
