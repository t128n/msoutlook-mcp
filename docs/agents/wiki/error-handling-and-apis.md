# Error Handling and APIs

## Error Handling (`t128n/msoutlook-mcp@6c8d5aa`)
- As of `t128n/msoutlook-mcp@6c8d5aa`, `src/types/errors.ts` defines `ErrorCode` (`AUTH_REQUIRED`, `AUTH_EXPIRED`, `ACCESS_DENIED`, `RATE_LIMITED`, `NOT_FOUND`, `INVALID_INPUT`, `API_ERROR`, `BROWSER_ERROR`, `NETWORK_ERROR`, `TIMEOUT`, `GUARDRAIL_BLOCKED`, `UNKNOWN`), `McpError`, `createError()`, `classifyHttpError()`, and `extractRetryAfter()`.
- As of `t128n/msoutlook-mcp@6c8d5aa`, `src/utils/http.ts` (`httpRequest`) wraps non-OK HTTP responses as `HTTP <status>: <errorText || statusText>` via `classifyHttpError()`.
- As of `t128n/msoutlook-mcp@6c8d5aa`, `src/tools/registry.ts` (`ToolRegistry.call()`, `fail()`, `responseForError()`) returns `{ data: { error: code, message?, ...detail }, isError: true }` and `fail()` omits `retryable`/`suggestions` unless passed in `detail`.
- As of `t128n/msoutlook-mcp@6c8d5aa`, there is no redaction or sanitization layer in `src/utils/logger.ts`, `src/utils/http.ts`, or `src/tools/registry.ts`.

## External APIs (`t128n/msoutlook-mcp@6c8d5aa`)
- **Exchange REST API v2.0** (`https://outlook.office.com/api/v2.0`): Preferred when an Outlook service token is available (`src/utils/auth-guards.ts`, `src/api/exchange-rest.ts`).
- **Microsoft Graph API v1.0** (`https://graph.microsoft.com/v1.0`): Fallback when Graph token has mail/calendar scopes (`src/api/graph-client.ts`, `src/auth/token-extractor.ts`).
- **Microsoft Substrate** (`https://substrate.office.com`): Token extraction and refresh supported (`src/auth/token-extractor.ts`, `src/auth/token-refresh-http.ts`).
- **Outlook Web (Playwright)** (`https://outlook.cloud.microsoft/mail/`): Interactive login (`outlook_login`) and headless SSO fallback (`src/browser/auth.ts`).

## Docs & CI (`t128n/msoutlook-mcp@6c8d5aa`)
- `.github/workflows/ci.yml` runs `npm run typecheck`, `npm test`, `npm run build`, and `npm run docs:check` (`scripts/docs-check.ts`).
- No `.github/ISSUE_TEMPLATE/` or GitHub Pages workflow exists as of `t128n/msoutlook-mcp@6c8d5aa`.
