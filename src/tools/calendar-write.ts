/**
 * Calendar Write tools ported to Microsoft Graph API.
 */

import {
  boolean,
  booleanProp,
  optionalString,
  requireString,
  schemaObject,
  stringProp,
  stringList,
} from "./args.js";
import { confirmRequired, sendAllowed } from "./guardrails.js";
import { fail, ok, type ToolContext, tool } from "./registry.js";
import {
  createEventDraft,
  sendEventInvites,
  respondMeeting,
} from "../api/calendar-api.js";

export function calendarWriteTools(ctx: ToolContext) {
  return [
    tool(
      "create_event_draft",
      "Create a draft calendar event. Does not send invitations.",
      schemaObject(
        {
          subject: stringProp("event subject"),
          start: stringProp("start time in ISO 8601 format"),
          end: stringProp("end time in ISO 8601 format"),
          location: stringProp("optional location"),
          body: stringProp("optional body/description"),
          attendees: stringProp("comma-separated attendee emails"),
        },
        ["subject", "start", "end"],
      ),
      async (args) => {
        const subject = requireString(args, "subject");
        const start = requireString(args, "start");
        const end = requireString(args, "end");
        const location = optionalString(args, "location");
        const body = optionalString(args, "body");
        const attendeesRaw = optionalString(args, "attendees");
        const attendees = attendeesRaw ? attendeesRaw.split(/[,;]/).map(s => s.trim()).filter(Boolean) : undefined;

        const res = await createEventDraft({
          subject,
          start,
          end,
          location,
          body,
          attendees,
        });

        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok({ ok: true, entry_id: res.value.entry_id });
      },
    ),

    tool(
      "send_event_invites",
      "Send meeting invitations for an event. Requires confirm=true and allow-send.",
      schemaObject(
        {
          entry_id: stringProp("event ID"),
          confirm: booleanProp("must be true to send invites", { default: false }),
        },
        ["entry_id"],
      ),
      async (args) => {
        const entryId = requireString(args, "entry_id");
        const confirmed = boolean(args, "confirm", false);
        if (!confirmed) return confirmRequired("send_event_invites");

        const sendCheck = sendAllowed(ctx.guardrails);
        if (sendCheck) return sendCheck;

        const res = await sendEventInvites({ entryId });
        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok({ ok: true, entry_id: entryId, invites_sent: true });
      },
    ),

    tool(
      "respond_meeting",
      "Respond to a meeting invitation (accept, decline, tentative). Requires confirm=true.",
      schemaObject(
        {
          entry_id: stringProp("event ID"),
          response: stringProp("response: 'accept', 'decline', or 'tentative'"),
          send_response: booleanProp("send response email to organizer", { default: true }),
          comment: stringProp("optional comment to include in response"),
          confirm: booleanProp("must be true to respond", { default: false }),
        },
        ["entry_id", "response"],
      ),
      async (args) => {
        const entryId = requireString(args, "entry_id");
        const response = requireString(args, "response") as 'accept' | 'decline' | 'tentative';
        const sendResponse = boolean(args, "send_response", true);
        const comment = optionalString(args, "comment");
        const confirmed = boolean(args, "confirm", false);

        if (!confirmed) return confirmRequired("respond_meeting");

        const res = await respondMeeting({ entryId, response, sendResponse, comment });
        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok({ ok: true, entry_id: entryId, response });
      },
    ),
  ];
}
