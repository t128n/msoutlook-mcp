/**
 * Mail Write tools with guardrails.
 */

import { splitRecipients } from "./util.js";
import {
  arrayProp,
  boolean,
  booleanProp,
  optionalString,
  requireString,
  schemaObject,
  stringList,
  stringProp,
} from "./args.js";
import {
  checkRecipients,
  confirmRequired,
  fromMailboxAllowed,
  sendAllowed,
} from "./guardrails.js";
import { fail, ok, type ToolContext, tool } from "./registry.js";
import {
  createDraft,
  sendDraft,
  replyMail,
  moveMail,
  markRead,
  flagMail,
} from "../api/mail-api.js";

export function mailWriteTools(ctx: ToolContext) {
  return [
    tool(
      "create_draft",
      "Create a draft in Outlook's Drafts folder. Never sends. Recipients are checked against the allowlist.",
      schemaObject(
        {
          to: stringProp("recipient(s), separated by ',' or ';'"),
          subject: stringProp("mail subject"),
          body: stringProp("body, plain text or HTML"),
          cc: stringProp("optional Cc recipients"),
          bcc: stringProp("optional Bcc recipients"),
          html: booleanProp("interpret body as HTML", { default: false }),
          attachments: arrayProp("absolute paths to local files"),
          from_mailbox: stringProp("shared mailbox address or DisplayName"),
        },
        ["to", "subject", "body"],
      ),
      async (args) => {
        const to = splitRecipients(requireString(args, "to"));
        const cc = splitRecipients(optionalString(args, "cc"));
        const bcc = splitRecipients(optionalString(args, "bcc"));
        const subject = requireString(args, "subject");
        const body = requireString(args, "body");
        const html = boolean(args, "html", false);
        const attachments = stringList(args, "attachments");
        const fromMailbox = optionalString(args, "from_mailbox");

        const blocked =
          checkRecipients(ctx.guardrails, [...to, ...cc, ...bcc]) ??
          fromMailboxAllowed(ctx.guardrails, fromMailbox);
        if (blocked) return blocked;

        const res = await createDraft({
          to,
          cc,
          bcc,
          subject,
          body,
          html,
          attachments,
        });

        if (!res.ok) return fail(res.error.code, res.error.message);

        return ok({
          ok: true,
          entry_id: res.value.entry_id,
          to,
          cc,
          bcc,
          subject,
          drafts_folder: "Drafts",
        });
      },
    ),

    tool(
      "send_draft",
      "Send an existing draft. Requires confirm=true and allow-send enabled.",
      schemaObject(
        {
          entry_id: stringProp("message ID of draft"),
          confirm: booleanProp("must be true to send", { default: false }),
        },
        ["entry_id"],
      ),
      async (args) => {
        const entryId = requireString(args, "entry_id");
        const confirmed = boolean(args, "confirm", false);
        if (!confirmed) return confirmRequired("send_draft");

        const sendCheck = sendAllowed(ctx.guardrails);
        if (sendCheck) return sendCheck;

        const res = await sendDraft({ entryId });
        if (!res.ok) return fail(res.error.code, res.error.message);

        return ok({ ok: true, entry_id: entryId, sent: true });
      },
    ),

    tool(
      "reply_mail",
      "Reply to a mail. By default creates a draft. Direct sending requires confirm=true and allow-send.",
      schemaObject(
        {
          entry_id: stringProp("message ID to reply to"),
          body: stringProp("reply message body"),
          reply_all: booleanProp("reply to all recipients", { default: false }),
          html: booleanProp("interpret body as HTML", { default: false }),
          send: booleanProp("send immediately instead of drafting", { default: false }),
          confirm: booleanProp("must be true if send=true", { default: false }),
        },
        ["entry_id", "body"],
      ),
      async (args) => {
        const entryId = requireString(args, "entry_id");
        const body = requireString(args, "body");
        const replyAll = boolean(args, "reply_all", false);
        const html = boolean(args, "html", false);
        const send = boolean(args, "send", false);
        const confirmed = boolean(args, "confirm", false);

        if (send) {
          if (!confirmed) return confirmRequired("reply_mail");
          const sendCheck = sendAllowed(ctx.guardrails);
          if (sendCheck) return sendCheck;
        }

        const res = await replyMail({ entryId, body, replyAll, html, send });
        if (!res.ok) return fail(res.error.code, res.error.message);

        return ok({
          ok: true,
          entry_id: res.value.entry_id,
          sent: res.value.sent,
        });
      },
    ),

    tool(
      "move_mail",
      "Move a mail to another folder. Requires confirm=true.",
      schemaObject(
        {
          entry_id: stringProp("message ID to move"),
          folder: stringProp("destination folder name or ID"),
          confirm: booleanProp("must be true to apply move", { default: false }),
        },
        ["entry_id", "folder"],
      ),
      async (args) => {
        const entryId = requireString(args, "entry_id");
        const folder = requireString(args, "folder");
        const confirmed = boolean(args, "confirm", false);
        if (!confirmed) return confirmRequired("move_mail");

        const res = await moveMail({ entryId, folder });
        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok({ ok: true, entry_id: entryId, destination_folder: folder });
      },
    ),

    tool(
      "mark_read",
      "Mark a mail as read or unread. Requires confirm=true.",
      schemaObject(
        {
          entry_id: stringProp("message ID"),
          unread: booleanProp("true to mark as unread, false to mark as read", { default: false }),
          confirm: booleanProp("must be true to update status", { default: false }),
        },
        ["entry_id"],
      ),
      async (args) => {
        const entryId = requireString(args, "entry_id");
        const unread = boolean(args, "unread", false);
        const confirmed = boolean(args, "confirm", false);
        if (!confirmed) return confirmRequired("mark_read");

        const res = await markRead({ entryId, unread });
        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok({ ok: true, entry_id: entryId, is_read: !unread });
      },
    ),

    tool(
      "flag_mail",
      "Flag or unflag a mail. Requires confirm=true.",
      schemaObject(
        {
          entry_id: stringProp("message ID"),
          flag_status: stringProp("status: 'flagged', 'complete', or 'notFlagged'", { default: "flagged" }),
          confirm: booleanProp("must be true to update flag", { default: false }),
        },
        ["entry_id"],
      ),
      async (args) => {
        const entryId = requireString(args, "entry_id");
        const flagStatus = optionalString(args, "flag_status") ?? "flagged";
        const confirmed = boolean(args, "confirm", false);
        if (!confirmed) return confirmRequired("flag_mail");

        const res = await flagMail({ entryId, flagStatus });
        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok({ ok: true, entry_id: entryId, flag_status: flagStatus });
      },
    ),
  ];
}
