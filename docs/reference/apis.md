# APIs and architecture reference

This reference documents the upstream Microsoft APIs and browser automation surfaces that `msoutlook-mcp` uses. It also includes sequence diagrams for authentication, API selection, and error handling.

## External APIs

`msoutlook-mcp` calls three Microsoft service endpoints and uses Playwright for browser sign-in.

### Exchange REST API v2.0

- **Base URL**: `https://outlook.office.com/api/v2.0`
- **Role**: Primary API for mail, calendar, contacts, and inbox rules when a fresh Outlook service token is available.
- **Payload adaptation**: [`GraphRequest`](../../internal/api/graph_client.go) sends camelCase Graph-style request bodies by default. When `IsExchangeRestBaseURL(baseUrl)` is true, [`ToExchangeRestPayload`](../../internal/api/exchange_rest.go) converts them to PascalCase (mapping `contentType`, attendee `type`, `flagStatus`, and `@odata.type`).
- **Learn**: [Session and tokens](../learn.md#session-and-tokens)

### Microsoft Graph API v1.0

- **Base URL**: `https://graph.microsoft.com/v1.0`
- **Role**: Fallback API when no fresh Outlook service token is available and the cached Graph token carries mail or calendar scopes (`HasGraphMailScopes` in [`internal/auth/token_extractor.go`](../../internal/auth/token_extractor.go)).
- **Payload format**: Standard Microsoft Graph camelCase JSON payloads without PascalCase translation.
- **Learn**: [Tools and modes](../learn.md#tools-and-modes)

### Microsoft Substrate

- **Base URL**: `https://substrate.office.com`
- **Role**: Search and Substrate-backed token target (`SCOPES.Substrate` in [`internal/constants/constants.go`](../../internal/constants/constants.go)).
- **Token acquisition**: [`RequireSubstrateTokenAsync`](../../internal/authguards/auth_guards.go) extracts the token from the encrypted Microsoft Authentication Library (MSAL) browser cache via `ExtractSubstrateToken`. It calls `RefreshCoreTokens` when the token is near expiry.
- **Learn**: [Session and tokens](../learn.md#session-and-tokens)

### Outlook Web via Playwright

- **Origin**: `https://outlook.cloud.microsoft/mail/` (and `outlook.office.com`)
- **Role**: Interactive sign-in for [`outlook_login`](tools.md#outlook_login) and headless single sign-on (SSO) fallback when direct HTTP token refresh fails ([`internal/browser/auth.go`](../../internal/browser/auth.go), [`internal/browser/context.go`](../../internal/browser/context.go)).
- **Persistence**: Saves browser cookies and MSAL `localStorage` entries (encrypted with AES-256-GCM) under `$XDG_STATE_HOME/msoutlook-mcp` (`~/.local/state/msoutlook-mcp` by default on macOS and Linux), `%LOCALAPPDATA%\msoutlook-mcp` on Windows, or [`MSOUTLOOK_MCP_HOME`](configuration.md#msoutlook_mcp_home).
- **Learn**: [Session and tokens](../learn.md#session-and-tokens)

## Sequence diagrams

These diagrams trace authentication, API selection, and error classification from caller to upstream service.

### Authentication and token refresh flow

`outlook_login` establishes the initial browser session. Routine API calls refresh expiring tokens over HTTP against `login.microsoftonline.com` first. They fall back to headless Playwright SSO only when HTTP refresh fails ([Session and tokens](../learn.md#session-and-tokens)).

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
    else Expiring token refresh (RefreshCoreTokens)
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

Every [`GraphRequest`](../../internal/api/graph_client.go) call resolves its token and base URL through [`RequireApiTokenAsync`](../../internal/authguards/auth_guards.go). It prefers Exchange REST v2.0 and falls back to Microsoft Graph v1.0 when appropriate ([Tools and modes](../learn.md#tools-and-modes)).

```mermaid
sequenceDiagram
    participant Caller as Tool Handler
    participant Client as GraphRequest
    participant Guard as RequireApiTokenAsync
    participant Extractor as TokenExtractor
    participant Refresh as RefreshCoreTokens
    participant API as Exchange REST / Graph

    Caller->>Client: GraphRequest(path, { method, body })
    Client->>Guard: Request API token + baseUrl
    Guard->>Extractor: extractOutlookServiceToken()
    alt Fresh Outlook service token
        Extractor-->>Guard: token (outlook.office.com/api/v2.0)
    else Check Graph token
        Guard->>Extractor: extractGraphToken() + HasGraphMailScopes()
        alt Fresh Graph token with mail scopes
            Extractor-->>Guard: token (graph.microsoft.com/v1.0)
        else Both missing or expiring
            Guard->>Refresh: RefreshCoreTokens()
            Refresh-->>Guard: Refreshed session tokens
            Guard->>Extractor: Re-read Outlook, then Graph token
        end
    end
    Guard-->>Client: { token, baseUrl }
    alt IsExchangeRestBaseURL(baseUrl)
        Client->>Client: ToExchangeRestPayload(body) (PascalCase)
    end
    Client->>API: HTTP request with Bearer token
    API-->>Client: JSON response
    Client-->>Caller: Result<T, McpError>
```

### Tool execution, error classification, and safe reporting

The tool registry classifies HTTP, guardrail, and handler failures into [`ErrorCode`](errors.md) diagnostics. [`RedactString` and `RedactValue`](../../internal/diagnostics/redact.go) sanitize the payload before returning documentation links and safe reporting guidance ([Guardrails](../learn.md#guardrails)).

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
    Diag->>Diag: RedactString() & RedactValue() (strip JWT/Bearer/Cookie/Email)
    Diag-->>Registry: Diagnostic + docsUrl + reportable flag
    alt Reportable error (e.g. API_ERROR, API_SCHEMA_CHANGED, BROWSER_ERROR)
        Registry-->>Agent: isError: true, code, docsUrl, suggestions, reportIssue (sanitized template)
    else Non-reportable error (e.g. AUTH_REQUIRED, RATE_LIMITED, GUARDRAIL_BLOCKED)
        Registry-->>Agent: isError: true, code, docsUrl, suggestions
    end
```
