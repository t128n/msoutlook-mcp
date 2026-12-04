import type { Guardrails } from "../config/guardrails.js";
import { fail, type ToolResponse } from "./registry.js";

export function sendAllowed(guardrails: Guardrails): ToolResponse | null {
  const check = guardrails.canSend();
  if (check.ok) return null;
  return fail(check.code, check.message);
}

export function confirmRequired(tool: string): ToolResponse {
  return fail("CONFIRM_REQUIRED", undefined, {
    hint: `Call ${tool} with confirm=true. It changes Outlook state.`,
  });
}
