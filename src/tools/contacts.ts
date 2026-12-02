/**
 * Contact tools ported to Microsoft Graph API.
 */

import {
  integer,
  numberProp,
  requireString,
  schemaObject,
  stringProp,
} from "./args.js";
import { fail, ok, type ToolContext, tool } from "./registry.js";
import {
  searchContacts,
  getContactDetails,
} from "../api/contacts-api.js";

export function contactTools(ctx: ToolContext) {
  return [
    tool(
      "search_contacts",
      "Search personal and organizational contacts by name or email.",
      schemaObject(
        {
          query: stringProp("contact name or email prefix"),
          limit: numberProp("maximum contacts (default 20, max 100)", { default: 20, minimum: 1, maximum: 100 }),
        },
        ["query"],
      ),
      async (args) => {
        const query = requireString(args, "query");
        const limit = integer(args, "limit", 20, 1, 100);

        const res = await searchContacts({ query, limit });
        if (!res.ok) return fail(res.error.code, res.error.message);

        return ok({
          query,
          count: res.value.length,
          contacts: res.value,
        });
      },
    ),

    tool(
      "get_contact_details",
      "Get detailed information for a specific contact by ID.",
      schemaObject(
        {
          entry_id: stringProp("contact entry ID"),
        },
        ["entry_id"],
      ),
      async (args) => {
        const entryId = requireString(args, "entry_id");
        const res = await getContactDetails({ entryId });
        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok(res.value);
      },
    ),
  ];
}
