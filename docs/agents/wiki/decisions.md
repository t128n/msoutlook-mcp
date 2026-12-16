# Decisions

## 2026-12-04 — Error Reporting, Docs Hosting, and Workflow Alignment
- **Agent wiki location**: Agreed to store the persistent agent wiki in `docs/agents/wiki/`.
- **GitHub Pages SSG**: Chose **Astro Starlight** to host `docs/` on GitHub Pages (error mode docs, API documentation, sequence diagrams).
- **`vercel-labs/nostics` integration**: Agreed to use the `nostics` package directly if compatible, otherwise follow its diagnostic pattern (stable error codes, actionable fixes, docs URLs).
- **Execution workflow**: Agreed to write a spec and break it into tickets locally in this branch, then implement them.

## 2026-12-16 — Tool Parity Fixes (#34–#38)
- On `t128n/msoutlook-mcp@7faedbc` (followed by review fixes at `5340924`), implemented #34–#38 on Go `main` (`15bdd90`): 9 new tools (38 total), parameter wiring/cursor validation, attachment filename/path safety, event/meeting send-switch checks, docs realignment, and `cmd/docs-check` error-code/parameter drift rules.
- `config.json` remains minimal `{version, allow_send}`; `set_allow_send` persists the send switch and updates in-memory guardrails, and `allow_send` gates `update_event`, `delete_event`, `cancel_event`, `forward_mail(send=true)`, `reply_mail(send=true)`, `respond_meeting(send_response=true)`, `send_draft`, and `send_event_invites`.
- `delete_mail(permanent=true)` calls `POST .../permanentDelete`; default deletion moves the message to `deleteditems`.
- Local Node history from before the Go migration is preserved on local branch `node-implementation-34-38`; it was never pushed because `origin/main` moved to Go in #33.

## 2026-12-16 — Full Go Migration
- Migrated `msoutlook-mcp` from TypeScript/Node/Playwright to Go with 100% backwards compatibility for CLI, MCP tools, config, paths, encryption formats, errors, and events.
- Dropped npm/Node distribution artifacts per user decision; release archives are cross-compiled Go binaries.
- Browser automation now uses Chrome DevTools Protocol; Firefox selection falls back to Chromium-compatible browsers, and session capture stores cookies plus the active Outlook origin's localStorage.
- Browser launch prefers the `OUTLOOK_BROWSER` channel, then other pre-installed Chrome/Edge/Chromium binaries (headless launches run the pre-installed browser headlessly), and only then cached/downloaded Playwright browsers; the cached headless shell is reserved for headless launches.

## 2026-12-04 — Streamlined Config & Setup (`/grill-me`)
- **Minimal `config.json`**: Reduced `AppConfig` to `{ version: 1, allow_send: false }` (`allow_send` defaults to `false`). Removed `port`, `auto_launch_outlook`, `start_outlook_at_logon`, `poll_interval_ms`, `event_folders`, `log_level`, `allowed_recipients`, and `shared_mailboxes`; unknown legacy keys are silently ignored on load.
- **Auto-create on first run**: `loadConfig()` auto-creates `config.json` with defaults if missing instead of throwing `ConfigError`.
- **One-command setup**: `msoutlook setup` (and `msoutlook-mcp setup`) ensures `config.json` exists, runs browser login if needed, and prints the copy-paste MCP JSON snippet.
