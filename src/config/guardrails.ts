import { type AppConfig, loadConfig } from "./config.js";
import type { AppPaths } from "./paths.js";

/** Guardrail model ported from Astral0/outlook-com-mcp (MIT); see NOTICE. */
export interface GuardrailsStatus {
  allow_send_direct: boolean;
  policy: string;
}

export type SendCheck = { ok: true } | { ok: false; code: "ALLOW_SEND_DISABLED"; message: string };

/**
 * The send switch is read from disk at check time, not at startup, so flipping
 * it needs no restart.
 */
export class Guardrails {
  private readonly config: () => AppConfig;

  constructor(config: AppConfig | (() => AppConfig)) {
    this.config = typeof config === "function" ? config : () => config;
  }

  static fromPaths(paths: AppPaths): Guardrails {
    return new Guardrails(() => loadConfig(paths));
  }

  status(): GuardrailsStatus {
    const config = this.config();
    return {
      allow_send_direct: config.allow_send,
      policy:
        "create_draft never sends. Sending requires allow_send=true in config.json and confirm=true.",
    };
  }

  canSend(): SendCheck {
    if (this.config().allow_send) return { ok: true };
    return {
      ok: false,
      code: "ALLOW_SEND_DISABLED",
      message:
        "Sending is disabled. The draft is still saved; review it in Outlook and click Send, " +
        "or enable sending by setting allow_send: true in config.json.",
    };
  }
}
