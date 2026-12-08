# Quick start: CLI

Run `npm run cli -- setup` to auto-create `config.json` and sign in through your browser, then list your recent Outlook emails from a terminal.

This guide assumes no prior reading.

## 1. Install from source

The CLI is not published to npm. Clone the repository and install its dependencies:

```bash
git clone https://github.com/t128n/msoutlook-mcp.git
cd msoutlook-mcp
npm install
```

## 2. Run setup and check status

Run `npm run cli -- setup` to create `config.json` with safe defaults, complete browser sign-in if needed, and print the Model Context Protocol (MCP) client snippet. Then verify [`outlook_status`](reference/tools.md#outlook_status) (or use the `status` shorthand).

```bash
npm run cli -- setup
npm run cli -- status
```

## 3. List recent messages

Call [`list_mail`](reference/tools.md#list_mail) with `--limit 5` to print the five newest message summaries as JSON.

```bash
npm run cli -- list_mail --limit 5
```

## Complete workflow

Run these commands in order to set up your account, verify your identity, and list recent mail:

```bash
npm run cli -- setup
npm run cli -- whoami
npm run cli -- list_mail --limit 5
```

See [Learn](learn.md) for how [sessions](learn.md#session-and-tokens), [guardrails](learn.md#guardrails), and [pagination](learn.md#pagination-and-cursors) work.
