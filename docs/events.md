# MCP Events (SEP-3415)

`OUTLOOK_EVENTS=1` advertises `capabilities.extensions["io.modelcontextprotocol/events"]` and registers `events/list`, `events/poll` and `events/stream`.

## Configuration

| Environment Variable | Default | Description |
|---|---|---|
| `OUTLOOK_EVENTS` | `0` | Set to `1`, `true`, `yes`, or `on` to enable. |
| `OUTLOOK_EVENTS_INTERVAL_MS` | `30000` | Poll interval in milliseconds (clamped between 10s and 15m). |

## Event Types

### `outlook.mail.new`
Fires when new mail arrives in the inbox.
- Delivery modes: `poll`, `push`.
- Payload includes: `messageId`, `subject`, `senderName`, `senderAddress`, `receivedAt`, `preview`.
- Incremental cursors based on ISO timestamp ensure deduplicated delivery across restarts.
