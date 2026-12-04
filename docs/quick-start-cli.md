# Quick start: CLI

Install `msoutlook`, run `msoutlook setup` to auto-create `config.json` and sign in through your browser, and list your recent Outlook emails from a terminal.

This guide assumes no prior reading.

## 1. Install the package

Install `msoutlook-mcp` globally or run it with `npx`.

```bash
npm install -g msoutlook-mcp
```

## 2. Run setup and check status

Run `msoutlook setup` (or `npx msoutlook-mcp setup`) to create `config.json` with safe defaults, complete browser sign-in if needed, and print the Model Context Protocol (MCP) client snippet. Then verify [`outlook_status`](reference/tools.md#outlook_status) (or use the `status` shorthand).

```bash
msoutlook setup
msoutlook status
```

## 3. List recent messages

Call [`list_mail`](reference/tools.md#list_mail) with `--limit 5` to print the five newest message summaries as JSON.

```bash
msoutlook list_mail --limit 5
```

## Complete workflow

Run these commands in order to set up your account, verify your identity, and list recent mail:

```bash
msoutlook setup
msoutlook whoami
msoutlook list_mail --limit 5
```

See [Learn](learn.md) for how [sessions](learn.md#session-and-tokens), [guardrails](learn.md#guardrails), and [pagination](learn.md#pagination-and-cursors) work.
