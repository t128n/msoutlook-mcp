/**
 * Tool handlers for msoutlook-mcp.
 */

import { calendarReadTools } from "./calendar-read.js";
import { calendarWriteTools } from "./calendar-write.js";
import { contactTools } from "./contacts.js";
import { healthTools } from "./health.js";
import { mailReadTools } from "./mail-read.js";
import { mailWriteTools } from "./mail-write.js";
import { ruleTools } from "./rules.js";
import { authTools } from "./auth-tools.js";
import { ToolRegistry, type ToolContext } from "./registry.js";

export * from "./registry.js";
export { createTools };

function createTools(ctx: ToolContext): ToolRegistry {
  return new ToolRegistry([
    ...authTools(ctx),
    ...mailReadTools(ctx),
    ...mailWriteTools(ctx),
    ...healthTools(ctx),
    ...calendarReadTools(ctx),
    ...calendarWriteTools(ctx),
    ...ruleTools(ctx),
    ...contactTools(ctx),
  ], { version: ctx.version });
}
