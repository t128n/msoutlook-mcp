# Quick start: CLI

Run `go run ./cmd/msoutlook setup` to auto-create `config.json` and sign in through your browser, then list your recent Outlook emails from a terminal.

This guide assumes no prior reading.

## 1. Install from source

The CLI ships in the Go module source tree. Clone the repository and build it with Go:

```bash
git clone https://github.com/t128n/msoutlook-mcp.git
cd msoutlook-mcp
go build ./cmd/msoutlook
go build ./cmd/msoutlook-mcp
```

You can also run the CLI directly with `go run ./cmd/msoutlook`.

## 2. Run setup and check status

Run `go run ./cmd/msoutlook setup` to create `config.json` with safe defaults, complete browser sign-in if needed, and print the Model Context Protocol (MCP) client snippet. Then verify [`outlook_status`](reference/tools.md#outlook_status) (or use the `status` shorthand).

```bash
go run ./cmd/msoutlook setup
go run ./cmd/msoutlook status
```

## 3. List recent messages

Call [`list_mail`](reference/tools.md#list_mail) with `--limit 5` to print the five newest message summaries as JSON.

```bash
go run ./cmd/msoutlook list_mail --limit 5
```

## Complete workflow

Run these commands in order to set up your account, verify your identity, and list recent mail:

```bash
go run ./cmd/msoutlook setup
go run ./cmd/msoutlook whoami
go run ./cmd/msoutlook list_mail --limit 5
```

See [Learn](learn.md) for how [sessions](learn.md#session-and-tokens), [guardrails](learn.md#guardrails), and [pagination](learn.md#pagination-and-cursors) work.
