# Error Handling and APIs

## Error Handling (`t128n/msoutlook-mcp@6c8d5aa` — superseded on 2026-12-04 by `diagnostics-and-docs`)
- As of `t128n/msoutlook-mcp@6c8d5aa`, `src/types/errors.ts` defines `ErrorCode` (`AUTH_REQUIRED`, `AUTH_EXPIRED`, `ACCESS_DENIED`, `RATE_LIMITED`, `NOT_FOUND`, `INVALID_INPUT`, `API_ERROR`, `BROWSER_ERROR`, `NETWORK_ERROR`, `TIMEOUT`, `GUARDRAIL_BLOCKED`, `UNKNOWN`), `McpError`, `createError()`, `classifyHttpError()`, and `extractRetryAfter()`.
- As of `t128n/msoutlook-mcp@6c8d5aa`, `src/utils/http.ts` (`httpRequest`) wraps non-OK HTTP responses as `HTTP <status>: <errorText || statusText>` via `classifyHttpError()`.
- As of `t128n/msoutlook-mcp@6c8d5aa`, `src/tools/registry.ts` (`ToolRegistry.call()`, `fail()`, `responseForError()`) returns `{ data: { error: code, message?, ...detail }, isError: true }` and `fail()` omits `retryable`/`suggestions` unless passed in `detail`.
- As of `t128n/msoutlook-mcp@6c8d5aa`, there is no redaction or sanitization layer in `src/utils/logger.ts`, `src/utils/http.ts`, or `src/tools/registry.ts`.

## Error Handling & Reporting (2026-12-04, `diagnostics-and-docs` @ `8210b3a`)
- `src/diagnostics/catalog.ts` uses `nostics` (`defineDiagnostics`) with `docsBase` pointing to `https://t128n.github.io/msoutlook-mcp/reference/errors/#<code>` for all 13 `ErrorCode` values (including `API_SCHEMA_CHANGED`).
- `src/diagnostics/redact.ts` redacts Bearer tokens, JWTs, `Cookie`/`Set-Cookie` headers, email addresses, sensitive query/object keys, and tenant/user GUIDs in URL paths.
- `src/diagnostics/enrich.ts` + `src/tools/registry.ts` enrich all tool errors with `docsUrl`, `retryable`, `suggestions`, and (for reportable errors) `reportIssue` targeting `t128n/msoutlook-mcp` with `template=bug_report.yml` pre-filled form fields.
- `.github/ISSUE_TEMPLATE/bug_report.yml`, `docs/reference/errors.md`, `docs/reference/apis.md` (with Mermaid sequence diagrams), `site/` (Astro Starlight), and `.github/workflows/pages.yml` were added on `diagnostics-and-docs`.

## External APIs (`t128n/msoutlook-mcp@6c8d5aa`)
- **Exchange REST API v2.0** (`https://outlook.office.com/api/v2.0`): Preferred when an Outlook service token is available (`src/utils/auth-guards.ts`, `src/api/exchange-rest.ts`).
- **Microsoft Graph API v1.0** (`https://graph.microsoft.com/v1.0`): Fallback when Graph token has mail/calendar scopes (`src/api/graph-client.ts`, `src/auth/token-extractor.ts`).
- **Microsoft Substrate** (`https://substrate.office.com`): Token extraction and refresh supported (`src/auth/token-extractor.ts`, `src/auth/token-refresh-http.ts`).
- **Outlook Web (Playwright)** (`https://outlook.cloud.microsoft/mail/`): Interactive login (`outlook_login`) and headless SSO fallback (`src/browser/auth.ts`).

## Docs & CI (`t128n/msoutlook-mcp@6c8d5aa`)
- `.github/workflows/ci.yml` runs `npm run typecheck`, `npm test`, `npm run build`, and `npm run docs:check` (`scripts/docs-check.ts`).
- No `.github/ISSUE_TEMPLATE/` or GitHub Pages workflow exists as of `t128n/msoutlook-mcp@6c8d5aa`.
