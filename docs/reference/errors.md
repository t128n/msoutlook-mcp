# Errors reference

This reference documents every diagnostic `ErrorCode` defined in [`internal/diagnostics/catalog.go`](../../internal/diagnostics/catalog.go) and [`internal/types/errors.go`](../../internal/types/errors.go).

Before any diagnostic payload leaves the process, [`RedactString` and `RedactValue`](../../internal/diagnostics/redact.go) replace sensitive values with `[REDACTED]`. Redacted items include `Bearer` tokens, JSON Web Tokens (JWTs) starting with `eyJ...`, `Cookie` and `Set-Cookie` headers, email addresses, and fields such as `subject`, `body`, `recipients`, `tenantId`, and `userId`.

The example below looks up metadata and builds a diagnostic payload for `ErrorCode.API_ERROR`:

```go
import (
	"github.com/t128n/msoutlook-mcp/internal/diagnostics"
	"github.com/t128n/msoutlook-mcp/internal/types"
)

func diagnosticExample() {
	meta := diagnostics.GetDiagnosticMetadata(types.APIError)
	diag := diagnostics.CreateDiagnostic(types.APIError, diagnostics.DiagnosticOptions{
		Detail: "HTTP 503 Service Unavailable",
	})
	_, _ = meta, diag
}
```

## Safe issue reporting

When a tool fails with `reportable: true`, surface the redacted diagnostic metadata and offer to open an issue on `t128n/msoutlook-mcp`. Never include raw mailbox content, tokens, cookies, or email addresses. Errors with `reportable: false` indicate local user, session, input, or rate-limit conditions that you can resolve without filing a bug report.

## Authentication and authorization

These errors occur when a session token is missing, expired, or lacks permission.

### AUTH_REQUIRED

No valid Outlook, Graph, or Substrate session token is available.

- **Retryable**: `false`
- **Reportable**: `false` — resolve locally; do not file a bug report
- **How to fix**: Call [`outlook_login`](tools.md#outlook_login) to authenticate with Microsoft Outlook and persist a session.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens)

### AUTH_EXPIRED

The cached authentication session or Open Authorization (OAuth) token has expired or failed validation (`HTTP 401`).

- **Retryable**: `false`
- **Reportable**: `false` — resolve locally; do not file a bug report
- **How to fix**: Call [`outlook_login`](tools.md#outlook_login) to refresh or re-establish your Microsoft Outlook session.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens)

### ACCESS_DENIED

Microsoft Outlook rejected the request due to insufficient permissions or tenant policy (`HTTP 403`).

- **Retryable**: `false`
- **Reportable**: `false` — check account or tenant permissions locally; do not file a bug report
- **How to fix**: Verify account permissions for the target mailbox, folder, or calendar. Call [`outlook_login`](tools.md#outlook_login) if your session permissions changed.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens)

## Input, rate limits, and guardrails

These errors result from request throttling, invalid parameters, missing items, or safety guardrails.

### RATE_LIMITED

Microsoft APIs throttled the request because the client sent too many requests in a short window (`HTTP 429`).

- **Retryable**: `true`
- **Reportable**: `false` — transient throttling; do not file a bug report
- **How to fix**: Wait for the `Retry-After` interval before retrying and reduce request frequency.
- **Learn**: [Pagination and cursors](../learn.md#pagination-and-cursors)

### NOT_FOUND

Microsoft Outlook could not find the requested email, event, contact, folder, or attachment (`HTTP 404`).

- **Retryable**: `false`
- **Reportable**: `false` — verify the identifier or query locally; do not file a bug report
- **How to fix**: Verify the entry ID or search query and confirm the item still exists.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes)

### INVALID_INPUT

The tool arguments or request payload failed validation or server checks (`HTTP 400` / `422`).

- **Retryable**: `false`
- **Reportable**: `false` — fix the caller arguments locally; do not file a bug report
- **How to fix**: Check the tool parameter schema, required fields, and value constraints in the [Tools reference](tools.md).
- **Learn**: [Tools and modes](../learn.md#tools-and-modes)

### GUARDRAIL_BLOCKED

A safety guardrail (`allow_send` or `confirm=true`) blocked this write operation.

- **Retryable**: `false`
- **Reportable**: `false` — intentional safety block; do not file a bug report
- **How to fix**: Enable `allow_send` in `config.json` or pass `confirm=true` when intentionally performing a state-changing action.
- **Learn**: [Guardrails](../learn.md#guardrails)

## Upstream API, network, and runtime errors

These errors indicate upstream service failures, schema changes, browser automation issues, or network timeouts.

### API_ERROR

An upstream Microsoft API (Exchange REST, Microsoft Graph, or Substrate) returned an unexpected server error (`HTTP 5xx`).

- **Retryable**: `true`
- **Reportable**: `true`
- **How to fix**: Retry the request in case of a transient upstream outage.
- **Safe reporting**: If the error persists, report it to `t128n/msoutlook-mcp` using the redacted diagnostic summary. Include the tool name, HTTP status, endpoint family, and sanitized error message. Never include tokens, cookies, email addresses, or message bodies.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes)

### API_SCHEMA_CHANGED

The upstream Microsoft API response does not match the expected contract or schema.

- **Retryable**: `false`
- **Reportable**: `true`
- **How to fix**: Do not retry repeatedly; the upstream response shape changed and the client parser needs an update.
- **Safe reporting**: Report the issue to `t128n/msoutlook-mcp` with the tool name, API surface, and redacted field names. Strip any message content, subjects, or user identifiers.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes)

### BROWSER_ERROR

Playwright browser automation fails while authenticating or interacting with Outlook Web.

- **Retryable**: `false`
- **Reportable**: `true`
- **How to fix**: Verify Playwright Chromium or system browser installation (`OUTLOOK_BROWSER`) and confirm Outlook Web is reachable.
- **Safe reporting**: If persistent, report the issue to `t128n/msoutlook-mcp` with OS, Go version, browser mode, and redacted error stack. Never include session cookies or Microsoft Authentication Library (MSAL) cache contents.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens)

### NETWORK_ERROR

A network connectivity or transport error (such as `ECONNRESET` or DNS failure) blocks access to Microsoft Outlook endpoints.

- **Retryable**: `true`
- **Reportable**: `true`
- **How to fix**: Check internet, DNS, VPN, and proxy settings, then retry the operation.
- **Safe reporting**: Report only if the failure persists across healthy networks and looks like a client transport bug. Include only redacted error codes and hostnames.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens)

### TIMEOUT

The request or browser operation exceeds the configured timeout.

- **Retryable**: `true`
- **Reportable**: `false` — transient latency or oversized query; do not file a bug report unless reproducible on small requests
- **How to fix**: Retry the operation or reduce the requested `limit`, page size, or date range.
- **Learn**: [Pagination and cursors](../learn.md#pagination-and-cursors)

### UNKNOWN

An unexpected or unclassified error occurs inside `msoutlook-mcp`.

- **Retryable**: `false`
- **Reportable**: `true`
- **How to fix**: Verify input arguments and try again.
- **Safe reporting**: If reproducible, report the issue to `t128n/msoutlook-mcp` with the tool name, version, and redacted error message or stack. Never include tokens, cookies, email addresses, or mailbox data.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes)
