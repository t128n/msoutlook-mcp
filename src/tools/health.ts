/**
 * Health and status tools.
 */

import { schemaObject } from "./args.js";
import { fail, ok, type ToolContext, tool } from "./registry.js";
import { whoami } from "../api/mail-api.js";
import { hasSessionState, readTokenCache } from "../auth/session-store.js";
import { extractGraphToken, extractOutlookServiceToken, hasGraphMailScopes } from "../auth/token-extractor.js";

export function healthTools(ctx: ToolContext) {
  return [
    tool(
      "health_check",
      "Server diagnostic: Outlook web session state, active guardrails, and token status.",
      schemaObject({}, []),
      async () => {
        const guardrails = ctx.guardrails.status();
        const hasSession = hasSessionState();
        const outlookInfo = extractOutlookServiceToken();
        const graphInfo = extractGraphToken();
        const outlookValid = Boolean(outlookInfo && outlookInfo.expiry.getTime() > Date.now());
        const graphMailValid = Boolean(graphInfo && graphInfo.expiry.getTime() > Date.now() && hasGraphMailScopes(graphInfo.token));
        const tokenInfo = outlookValid ? outlookInfo : (graphMailValid ? graphInfo : (outlookInfo ?? graphInfo));
        const tokenValid = outlookValid || graphMailValid;

        return ok({
          version: ctx.version,
          platform: `${process.platform} ${process.arch}`,
          session_present: hasSession,
          token_valid: tokenValid,
          token_expiry: tokenInfo ? tokenInfo.expiry.toISOString() : null,
          guardrails,
          status: tokenValid ? "OK" : hasSession ? "NEEDS_REFRESH" : "AUTH_REQUIRED",
        });
      },
    ),

    tool(
      "guardrails_status",
      "Current guardrails configuration: allowed recipients, sending switch, and policies.",
      schemaObject({}, []),
      async () => {
        return ok(ctx.guardrails.status());
      },
    ),

    tool(
      "whoami",
      "Current Outlook user identity, email, and unread mail count.",
      schemaObject({}, []),
      async () => {
        const res = await whoami();
        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok(res.value);
      },
    ),
  ];
}
