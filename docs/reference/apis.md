# APIs and architecture reference

Reference for the upstream Microsoft APIs and browser automation surfaces used by `msoutlook-mcp`, along with end-to-end sequence diagrams for authentication, API selection, and error handling.

## External APIs

### Exchange REST API v2.0

- **Base URL**: `https://outlook.office.com/api/v2.0`
- **Role**: Primary API for mail, calendar, contacts, and inbox rules when a fresh Outlook service token is available.
- **Payload adaptation**: [`graphRequest`](../../src/api/graph-client.ts) sends camelCase Graph-style request bodies by default and converts them to PascalCase via [`toExchangeRestPayload`](../../src/api/exchange-rest.ts) (mapping `contentType`, attendee `type`, `flagStatus`, and `@odata.type`) when `isExchangeRestBaseUrl(baseUrl)` is true.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens).

### Microsoft Graph API v1.0

- **Base URL**: `https://graph.microsoft.com/v1.0`
- **Role**: Fallback API when no fresh Outlook service token is available and the cached Graph token carries mail/calendar scopes (`hasGraphMailScopes` in [`src/auth/token-extractor.ts`](../../src/auth/token-extractor.ts)).
- **Payload format**: Standard Microsoft Graph camelCase JSON payloads without PascalCase translation.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes).

### Microsoft Substrate

- **Base URL**: `https://substrate.office.com`
- **Role**: Search and Substrate-backed token target (`SCOPES.SUBSTRATE` in [`src/constants.ts`](../../src/constants.ts)).
- **Token acquisition**: Extracted from the encrypted MSAL browser cache via `extractSubstrateToken` and guarded by [`requireSubstrateTokenAsync`](../../src/utils/auth-guards.ts), refreshing through `refreshCoreTokens` when near expiry.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens).

### Outlook Web via Playwright

- **Origin**: `https://outlook.cloud.microsoft/mail/` (and `outlook.office.com`)
- **Role**: Interactive sign-in for [`outlook_login`](tools.md#outlook_login) and headless SSO fallback when direct HTTP token refresh fails ([`src/browser/auth.ts`](../../src/browser/auth.ts), [`src/browser/context.ts`](../../src/browser/context.ts)).
- **Persistence**: Saves browser cookies and MSAL `localStorage` entries (encrypted with AES-256-GCM) under `~/.outlook-mcp-server/` (or `MSOUTLOOK_MCP_HOME`).
- **Learn**: [Session and tokens](../learn.md#session-and-tokens).

## Sequence diagrams

### Authentication and token refresh flow

`outlook_login` establishes the initial browser session, while routine API calls refresh expiring tokens over HTTP against `login.microsoftonline.com` first and fall back to headless Playwright SSO only if HTTP refresh fails ([Session and tokens](../learn.md#session-and-tokens)).

```mermaid
sequenceDiagram
    actor User
    participant Tool as outlook_login / AuthGuard
    participant Store as SessionStore (AES-256-GCM)
    participant AAD as login.microsoftonline.com
    participant Browser as Playwright (Outlook Web)

    alt Initial sign-in (outlook_login)
        User->>Tool: Call outlook_login
        Tool->>Browser: Launch visible browser to outlook.cloud.microsoft/mail/
        User->>Browser: Complete interactive Microsoft sign-in
        Browser->>Store: Save encrypted cookies + MSAL localStorage
        Tool-->>User: status: SUCCESS
    else Expiring token refresh (refreshCoreTokens)
        Tool->>Store: Read MSAL refresh token & cache
        Tool->>AAD: POST /{tenantId}/oauth2/v2.0/token (outlook, graph, substrate)
        alt HTTP refresh succeeds
            AAD-->>Tool: New access + refresh tokens
            Tool->>Store: Persist updated MSAL tokens
        else HTTP refresh fails
            Tool->>Browser: Launch headless browser SSO
            Browser->>Store: Re-authenticate & save updated session
            Tool->>Store: Clear in-memory token cache
        end
    end
```

### API selection and Exchange REST vs. Graph fallback

Every [`graphRequest`](../../src/api/graph-client.ts) call resolves its token and base URL through [`requireApiTokenAsync`](../../src/utils/auth-guards.ts), preferring Exchange REST v2.0 and falling back to Microsoft Graph v1.0 when appropriate ([Tools and modes](../learn.md#tools-and-modes)).

```mermaid
sequenceDiagram
    participant Caller as Tool Handler
    participant Client as graphRequest
    participant Guard as requireApiTokenAsync
    participant Extractor as TokenExtractor
    participant Refresh as refreshCoreTokens
    participant API as Exchange REST / Graph

    Caller->>Client: graphRequest(path, { method, body })
    Client->>Guard: Request API token + baseUrl
    Guard->>Extractor: extractOutlookServiceToken()
    alt Fresh Outlook service token
        Extractor-->>Guard: token (outlook.office.com/api/v2.0)
    else Check Graph token
        Guard->>Extractor: extractGraphToken() + hasGraphMailScopes()
        alt Fresh Graph token with mail scopes
            Extractor-->>Guard: token (graph.microsoft.com/v1.0)
        else Both missing or expiring
            Guard->>Refresh: refreshCoreTokens()
            Refresh-->>Guard: Refreshed session tokens
            Guard->>Extractor: Re-read Outlook, then Graph token
        end
    end
    Guard-->>Client: { token, baseUrl }
    alt isExchangeRestBaseUrl(baseUrl)
        Client->>Client: toExchangeRestPayload(body) (PascalCase)
    end
    Client->>API: HTTP request with Bearer token
    API-->>Client: JSON response
    Client-->>Caller: Result<T, McpError>
```

### Tool execution, error classification, and safe reporting

Failures from HTTP requests, guardrails, or tool handlers are classified into [`ErrorCode`](errors.md) diagnostics, sanitized by [`redactString` and `redactValue`](../../src/diagnostics/redact.ts), and returned with documentation links and safe reporting guidance ([Guardrails](../learn.md#guardrails)).

```mermaid
sequenceDiagram
    actor Agent as AI Agent / CLI
    participant Registry as ToolRegistry.call
    participant Handler as Tool Handler
    participant HTTP as httpRequest / API
    participant Diag as Diagnostics & Redact

    Agent->>Registry: call(toolName, args)
    Registry->>Handler: Invoke tool handler
    alt Guardrail blocks write
        Handler-->>Registry: GUARDRAIL_BLOCKED
    else Upstream HTTP failure
        Handler->>HTTP: Send API request
        HTTP-->>Handler: Non-OK status (401/403/404/429/5xx)
        Handler->>HTTP: classifyHttpError(status)
        HTTP-->>Registry: McpError (code, retryable, suggestions)
    end
    Registry->>Diag: createDiagnostic(code, { detail, cause })
    Diag->>Diag: redactString() & redactValue() (strip JWT/Bearer/Cookie/Email)
    Diag-->>Registry: Diagnostic + docsUrl + reportable flag
    alt Reportable error (e.g. API_ERROR, API_SCHEMA_CHANGED, BROWSER_ERROR)
        Registry-->>Agent: isError: true, code, docsUrl, suggestions, reportIssue (sanitized template)
    else Non-reportable error (e.g. AUTH_REQUIRED, RATE_LIMITED, GUARDRAIL_BLOCKED)
        Registry-->>Agent: isError: true, code, docsUrl, suggestions
    end
```
