/**
 * Mail Read tools ported to Microsoft Graph API.
 */

import {
  boolean,
  booleanProp,
  integer,
  numberProp,
  oneOf,
  optionalString,
  requireString,
  schemaObject,
  stringProp,
} from "./args.js";
import { fail, ok, type ToolContext, ToolArgumentError, tool } from "./registry.js";
import { coverage, truncateUtf8 } from "./util.js";
import {
  listFolders,
  listMail,
  readMail,
  searchMail,
  downloadAttachment,
} from "../api/mail-api.js";

const DEFAULT_LIMIT = 20;
const MAX_LIMIT = 100;
const LIST_SORTS = ["newest", "oldest"] as const;

export function mailReadTools(ctx: ToolContext) {
  return [
    tool(
      "list_folders",
      "Tree of Outlook folders, up to max_depth levels. Read-only.",
      schemaObject(
        {
          max_depth: numberProp("maximum exploration depth (default 3, max 6)", { default: 3, minimum: 1, maximum: 6 }),
          mailbox: stringProp("optional store DisplayName or SMTP address"),
        },
        [],
      ),
      async (args) => {
        const maxDepth = integer(args, "max_depth", 3, 1, 6);
        const res = await listFolders(maxDepth);
        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok(res.value);
      },
    ),

    tool(
      "list_mail",
      "List recent mail from a folder. Summaries only, never a body. Returns truncated and coverage so a capped window is visible.",
      schemaObject(
        {
          folder: stringProp("'inbox' (default), 'sent', 'drafts', a sub-folder name, or a full path"),
          limit: numberProp("maximum number of mails (default 20, max 100)", {
            default: DEFAULT_LIMIT,
            minimum: 1,
            maximum: MAX_LIMIT,
          }),
          unread_only: booleanProp("only return unread items", { default: false }),
          since_iso: stringProp("only mail received at or after this ISO 8601 time"),
          sort: stringProp("newest (default) or oldest first", {
            enum: [...LIST_SORTS],
            default: "newest",
          }),
          cursor: stringProp("opaque next_cursor from the previous page"),
          mailbox: stringProp("optional store DisplayName or SMTP address"),
        },
        [],
      ),
      async (args) => {
        const folder = optionalString(args, "folder") ?? "inbox";
        const limit = integer(args, "limit", DEFAULT_LIMIT, 1, MAX_LIMIT);
        const unreadOnly = boolean(args, "unread_only", false);
        const sinceIso = optionalString(args, "since_iso");
        const sort = oneOf(args, "sort", LIST_SORTS, "newest");
        const cursor = optionalString(args, "cursor");

        const res = await listMail({
          folder,
          limit,
          unreadOnly,
          sinceIso,
          sort,
          cursor,
        });

        if (!res.ok) return fail(res.error.code, res.error.message);

        const items = res.value.items;
        return ok({
          folder,
          count: items.length,
          truncated: Boolean(res.value.next_cursor),
          next_cursor: res.value.next_cursor,
          coverage: coverage(items.map(i => ({ received_at: i.received_time }))),
          items,
        });
      },
    ),

    tool(
      "read_mail",
      "Read one mail by its entry_id. Body, recipients, flags and attachments.",
      schemaObject(
        {
          entry_id: stringProp("message ID"),
          include_html: booleanProp("include raw HTML body", { default: false }),
          max_body_bytes: numberProp("maximum bytes for body (default 50000)"),
          attachments: stringProp("attachment handling mode", {
            enum: ["none", "metadata", "base64"],
            default: "metadata",
          }),
        },
        ["entry_id"],
      ),
      async (args) => {
        const entryId = requireString(args, "entry_id");
        const includeHtml = boolean(args, "include_html", false);
        const maxBodyBytes = integer(args, "max_body_bytes", 50000, 0, 500000);
        const attachments = oneOf(args, "attachments", ["none", "metadata", "base64"] as const, "metadata");

        const res = await readMail({
          entryId,
          includeHtml,
          maxBodyBytes,
          attachments,
        });

        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok(res.value);
      },
    ),

    tool(
      "search_mail",
      "Search mail across folders using keywords or queries.",
      schemaObject(
        {
          query: stringProp("search query string"),
          folder: stringProp("folder to search in (default entire mailbox)"),
          limit: numberProp("maximum items (default 20, max 100)", { default: DEFAULT_LIMIT, minimum: 1, maximum: MAX_LIMIT }),
          cursor: stringProp("pagination cursor"),
        },
        ["query"],
      ),
      async (args) => {
        const query = requireString(args, "query");
        const folder = optionalString(args, "folder");
        const limit = integer(args, "limit", DEFAULT_LIMIT, 1, MAX_LIMIT);
        const cursor = optionalString(args, "cursor");

        const res = await searchMail({ query, folder, limit, cursor });
        if (!res.ok) return fail(res.error.code, res.error.message);

        return ok({
          query,
          count: res.value.items.length,
          truncated: Boolean(res.value.next_cursor),
          next_cursor: res.value.next_cursor,
          items: res.value.items,
        });
      },
    ),

    tool(
      "download_attachment",
      "Download an attachment by message ID and attachment index.",
      schemaObject(
        {
          entry_id: stringProp("message ID"),
          index: numberProp("attachment index (0-based)"),
          dest_dir: stringProp("local directory to save file"),
        },
        ["entry_id", "index", "dest_dir"],
      ),
      async (args) => {
        const entryId = requireString(args, "entry_id");
        const index = integer(args, "index", 0, 0, 100);
        const destDir = requireString(args, "dest_dir");

        const res = await downloadAttachment({ entryId, index, destDir });
        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok(res.value);
      },
    ),
  ];
}
