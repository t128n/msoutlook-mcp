# Quick start: CLI

Install `msoutlook`, sign in once through your browser, and list your recent Outlook emails from a terminal.

This quick start assumes no prior reading.

## 1. Install the package

Install `msoutlook-mcp` globally or run it with `npx`.

```bash
npm install -g msoutlook-mcp
```

## 2. Sign in and check status

Run [`outlook_login`](reference/tools.md#outlook_login) via the [CLI](learn.md#tools-and-modes) (`login` is accepted as shorthand for [`outlook_login`](reference/tools.md#outlook_login)), then check [`outlook_status`](reference/tools.md#outlook_status).

```bash
msoutlook login
msoutlook status
```

## 3. List recent messages

Call [`list_mail`](reference/tools.md#list_mail) with `--limit 5` to print the five newest message summaries as JSON.

```bash
msoutlook list_mail --limit 5
```

## Complete workflow

```bash
msoutlook login
msoutlook whoami
msoutlook list_mail --limit 5
```

See [Learn](learn.md) for how [sessions](learn.md#session-and-tokens), [guardrails](learn.md#guardrails), and [pagination](learn.md#pagination-and-cursors) work.
