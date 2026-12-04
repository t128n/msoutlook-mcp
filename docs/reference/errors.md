# Errors reference

Hand-written reference for every diagnostic `ErrorCode` defined in [`src/diagnostics/catalog.ts`](../../src/diagnostics/catalog.ts) and [`src/types/errors.ts`](../../src/types/errors.ts).

All diagnostic payloads pass through [`redactString` and `redactValue`](../../src/diagnostics/redact.ts) before leaving the process so `Bearer` tokens, JWTs (`eyJ...`), `Cookie` / `Set-Cookie` headers, email addresses, and sensitive fields (`subject`, `body`, `recipients`, `tenantId`, `userId`, etc.) are replaced with `[REDACTED]`.

```ts
import { createDiagnostic, getDiagnosticMetadata } from '../../src/diagnostics/catalog.js';
import { ErrorCode } from '../../src/types/errors.js';

const meta = getDiagnosticMetadata(ErrorCode.API_ERROR);
const diag = createDiagnostic(ErrorCode.API_ERROR, {
  detail: 'HTTP 503 Service Unavailable',
});
```

## Safe issue reporting

When a tool fails with a **reportable** diagnostic (`reportable: true`), AI agents should surface the redacted diagnostic metadata and offer to open an issue on `t128n/msoutlook-mcp` without adding raw mailbox content, tokens, cookies, or email addresses. Non-reportable errors (`reportable: false`) indicate user, session, input, or rate-limit conditions that can be resolved locally without filing a bug report.

## Authentication and authorization

### AUTH_REQUIRED

Authentication is required because no valid Outlook, Graph, or Substrate session token is available.

- **Retryable**: `false`
- **Reportable**: `false` — resolve locally; do not file a bug report.
- **How to fix**: Call [`outlook_login`](tools.md#outlook_login) to authenticate with Microsoft Outlook and persist a session.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens).

### AUTH_EXPIRED

The cached authentication session or OAuth token has expired or been rejected (`HTTP 401`).

- **Retryable**: `false`
- **Reportable**: `false` — resolve locally; do not file a bug report.
- **How to fix**: Call [`outlook_login`](tools.md#outlook_login) to refresh or re-establish your Microsoft Outlook session.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens).

### ACCESS_DENIED

Microsoft Outlook rejected the request due to insufficient permissions or tenant policy (`HTTP 403`).

- **Retryable**: `false`
- **Reportable**: `false` — check account/tenant permissions locally; do not file a bug report.
- **How to fix**: Verify account permissions for the target mailbox, folder, or calendar, and call [`outlook_login`](tools.md#outlook_login) if your session permissions recently changed.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens).

## Input, rate limits, and guardrails

### RATE_LIMITED

Microsoft APIs throttled the request because too many requests were sent in a short window (`HTTP 429`).

- **Retryable**: `true`
- **Reportable**: `false` — transient throttling; do not file a bug report.
- **How to fix**: Wait for the `Retry-After` interval before retrying and reduce request frequency.
- **Learn**: [Pagination and cursors](../learn.md#pagination-and-cursors).

### NOT_FOUND

The requested email, event, contact, folder, or attachment could not be found (`HTTP 404`).

- **Retryable**: `false`
- **Reportable**: `false` — verify the identifier or query locally; do not file a bug report.
- **How to fix**: Verify the entry ID or search query and confirm the item still exists.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### INVALID_INPUT

The tool arguments or request payload failed validation or were rejected by the server (`HTTP 400` / `422`).

- **Retryable**: `false`
- **Reportable**: `false` — fix the caller arguments locally; do not file a bug report.
- **How to fix**: Check the tool parameter schema, required fields, and value constraints in the [Tools reference](tools.md).
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### GUARDRAIL_BLOCKED

A safety guardrail (`allow_send`, `allowed_recipients`, `shared_mailboxes`, or `confirm=true`) blocked this write operation.

- **Retryable**: `false`
- **Reportable**: `false` — intentional safety block; do not file a bug report.
- **How to fix**: Update `config.json` guardrails/allowlist or pass `confirm=true` when intentionally performing a state-changing action.
- **Learn**: [Guardrails](../learn.md#guardrails).

## Upstream API, network, and runtime errors

### API_ERROR

An upstream Microsoft API (Exchange REST, Microsoft Graph, or Substrate) returned an unexpected server error (typically `HTTP 5xx`).

- **Retryable**: `true`
- **Reportable**: `true`
- **How to fix**: Retry the request in case of a transient upstream outage.
- **Safe reporting**: If the error persists, report the issue to `t128n/msoutlook-mcp` using the redacted diagnostic summary (tool name, HTTP status, endpoint family, and sanitized error message). Never include tokens, cookies, email addresses, or message bodies.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### API_SCHEMA_CHANGED

The upstream Microsoft API response did not match the expected contract or schema.

- **Retryable**: `false`
- **Reportable**: `true`
- **How to fix**: Do not retry repeatedly; the upstream response shape likely changed and the client parser needs an update.
- **Safe reporting**: Report the issue to `t128n/msoutlook-mcp` with the tool name, API surface (Exchange REST vs. Graph vs. Substrate), and redacted structural diff/field names. Strip any message content, subjects, or user identifiers.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### BROWSER_ERROR

Playwright browser automation failed while authenticating or interacting with Outlook Web.

- **Retryable**: `false`
- **Reportable**: `true`
- **How to fix**: Verify Playwright Chromium / system browser installation (`OUTLOOK_BROWSER`) and confirm Outlook Web is reachable.
- **Safe reporting**: If persistent, report the issue to `t128n/msoutlook-mcp` with OS, Node.js version, browser mode, and redacted error stack. Never include session cookies or MSAL cache contents.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens).

### NETWORK_ERROR

A network connectivity or transport error (for example `ECONNRESET` or DNS failure) prevented reaching Microsoft Outlook endpoints.

- **Retryable**: `true`
- **Reportable**: `true`
- **How to fix**: Check internet, DNS, VPN, and proxy settings, then retry the operation.
- **Safe reporting**: Only report if the failure persists across healthy networks and appears to be a client transport bug; include only redacted error codes and hostnames.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens).

### TIMEOUT

The request or browser operation exceeded the configured timeout.

- **Retryable**: `true`
- **Reportable**: `false` — transient latency or oversized query; do not file a bug report unless reproducible on small requests.
- **How to fix**: Retry the operation or reduce the requested `limit` / page size or date range.
- **Learn**: [Pagination and cursors](../learn.md#pagination-and-cursors).

### UNKNOWN

An unexpected or unclassified error occurred inside `msoutlook-mcp`.

- **Retryable**: `false`
- **Reportable**: `true`
- **How to fix**: Verify input arguments and try again.
- **Safe reporting**: If reproducible, report the issue to `t128n/msoutlook-mcp` with the tool name, `msoutlook-mcp` version, and redacted error message/stack. Ensure no tokens, cookies, email addresses, or mailbox data are included.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).
