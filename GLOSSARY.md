# Glossary

Use these terms with this exact spelling and casing across all documentation.

- **allowlist**: The `allowed_recipients` list of permitted recipient addresses, domains, or regular expressions in `config.json`.
- **CLI**: The `msoutlook` command-line interface that invokes the server's tool registry from a shell.
- **cursor**: An opaque pagination token returned as `next_cursor` when a list or search result is truncated.
- **draft**: An unsent email message or calendar event saved in Outlook before sending.
- **entry ID**: The unique identifier (`entry_id`) of an email message, calendar event, or contact.
- **guardrail**: A safety check enforced on write tools: `allow_send`, the allowlist, `shared_mailboxes`, and `confirm=true`.
- **MCP event**: An opt-in notification emitted under the `io.modelcontextprotocol/events` extension (`outlook.mail.new`).
- **MCP server**: The `msoutlook-mcp` stdio process that exposes Outlook tools, resources, and events to an MCP client.
- **send switch**: The `allow_send` boolean in `config.json` that gates all outgoing mail and meeting invitations.
- **session**: The encrypted browser storage state (cookies and MSAL cache entries) saved under `~/.outlook-mcp-server/`.
- **token**: A short-lived OAuth2 bearer credential extracted from the session (Outlook service token, Graph token, or Substrate token).
- **tool**: A named operation registered on the server and exposed to both MCP clients and the CLI.
