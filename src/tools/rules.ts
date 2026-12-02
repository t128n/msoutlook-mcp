/**
 * Rule tools ported to Microsoft Graph API.
 */

import {
  boolean,
  booleanProp,
  integer,
  numberProp,
  requireString,
  schemaObject,
  stringProp,
} from "./args.js";
import { confirmRequired } from "./guardrails.js";
import { fail, ok, type ToolContext, tool } from "./registry.js";
import {
  listRules,
  createRule,
  toggleRule,
  deleteRule,
} from "../api/rules-api.js";

export function ruleTools(ctx: ToolContext) {
  return [
    tool(
      "list_rules",
      "List inbox rules and their status. Read-only.",
      schemaObject({}, []),
      async () => {
        const res = await listRules();
        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok(res.value);
      },
    ),

    tool(
      "create_rule",
      "Create an inbox rule. Requires confirm=true.",
      schemaObject(
        {
          name: stringProp("rule display name"),
          sequence: numberProp("execution order sequence number (default 1)", { default: 1 }),
          conditions: { type: "object", description: "JSON conditions matching Graph RulePredicates" },
          actions: { type: "object", description: "JSON actions matching Graph RuleActions" },
          confirm: booleanProp("must be true to create rule", { default: false }),
        },
        ["name", "conditions", "actions"],
      ),
      async (args) => {
        const name = requireString(args, "name");
        const sequence = integer(args, "sequence", 1, 1, 100);
        const conditions = (args["conditions"] || {}) as Record<string, unknown>;
        const actions = (args["actions"] || {}) as Record<string, unknown>;
        const confirmed = boolean(args, "confirm", false);

        if (!confirmed) return confirmRequired("create_rule");

        const res = await createRule({ displayName: name, sequence, conditions, actions });
        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok({ ok: true, id: res.value.id });
      },
    ),

    tool(
      "toggle_rule",
      "Enable or disable an inbox rule. Requires confirm=true.",
      schemaObject(
        {
          rule_id: stringProp("rule ID"),
          enabled: booleanProp("true to enable, false to disable"),
          confirm: booleanProp("must be true to update rule", { default: false }),
        },
        ["rule_id", "enabled"],
      ),
      async (args) => {
        const ruleId = requireString(args, "rule_id");
        const enabled = boolean(args, "enabled", true);
        const confirmed = boolean(args, "confirm", false);

        if (!confirmed) return confirmRequired("toggle_rule");

        const res = await toggleRule({ ruleId, enabled });
        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok({ ok: true, rule_id: ruleId, enabled });
      },
    ),

    tool(
      "delete_rule",
      "Delete an inbox rule. Requires confirm=true.",
      schemaObject(
        {
          rule_id: stringProp("rule ID to delete"),
          confirm: booleanProp("must be true to delete", { default: false }),
        },
        ["rule_id"],
      ),
      async (args) => {
        const ruleId = requireString(args, "rule_id");
        const confirmed = boolean(args, "confirm", false);

        if (!confirmed) return confirmRequired("delete_rule");

        const res = await deleteRule({ ruleId });
        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok({ ok: true, rule_id: ruleId, deleted: true });
      },
    ),
  ];
}
