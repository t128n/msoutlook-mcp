/**
 * Authentication tools for login and session status.
 */

import { boolean, booleanProp, schemaObject } from "./args.js";
import { fail, ok, type ToolContext, tool } from "./registry.js";
import { createBrowserContext, closeBrowser } from "../browser/context.js";
import { ensureAuthenticated } from "../browser/auth.js";
import { hasSessionState, clearAllLocalData } from "../auth/session-store.js";
import { extractGraphToken, extractOutlookServiceToken, extractSubstrateToken, hasGraphMailScopes } from "../auth/token-extractor.js";
import { refreshCoreTokens } from "../auth/token-refresh.js";

export function authTools(ctx: ToolContext) {
  return [
    tool(
      "outlook_login",
      "Trigger manual Outlook login flow via browser. Opens a browser window for sign-in if needed.",
      schemaObject(
        {
          force: booleanProp("clear existing local credentials and sign in from scratch", { default: false }),
        },
        [],
      ),
      async (args) => {
        const force = boolean(args, "force", false);
        if (force) {
          clearAllLocalData();
        }

        // Try HTTP refresh first if not force
        if (!force && hasSessionState()) {
          const refreshRes = await refreshCoreTokens();
          if (refreshRes.ok) {
            return ok({ status: "ALREADY_AUTHENTICATED", message: "Existing session refreshed successfully." });
          }
        }

        let manager;
        try {
          manager = await createBrowserContext({ headless: false, freshProfile: force });
          await ensureAuthenticated(manager.page, manager.context, undefined, true, false);
          await closeBrowser(manager);
          return ok({ status: "SUCCESS", message: "Outlook login completed and session saved." });
        } catch (e) {
          if (manager) await closeBrowser(manager).catch(() => {});
          return fail("LOGIN_FAILED", e instanceof Error ? e.message : String(e));
        }
      },
    ),

    tool(
      "outlook_status",
      "Check Outlook authentication and session state.",
      schemaObject({}, []),
      async () => {
        const hasSession = hasSessionState();
        const outlookToken = extractOutlookServiceToken();
        const graphToken = extractGraphToken();
        const substrateToken = extractSubstrateToken();
        const outlookValid = Boolean(outlookToken && outlookToken.expiry.getTime() > Date.now());
        const graphValid = Boolean(graphToken && graphToken.expiry.getTime() > Date.now());
        const apiValid = outlookValid || Boolean(graphToken && graphValid && hasGraphMailScopes(graphToken.token));

        return ok({
          has_session: hasSession,
          outlook_token: outlookValid,
          outlook_expiry: outlookToken ? outlookToken.expiry.toISOString() : null,
          graph_token: graphValid,
          graph_expiry: graphToken ? graphToken.expiry.toISOString() : null,
          substrate_token: Boolean(substrateToken && substrateToken.expiry.getTime() > Date.now()),
          status: apiValid ? "AUTHENTICATED" : hasSession ? "NEEDS_REFRESH" : "NOT_AUTHENTICATED",
        });
      },
    ),
  ];
}
