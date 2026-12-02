/**
 * Calendar Read tools ported to Microsoft Graph API.
 */

import {
  boolean,
  booleanProp,
  integer,
  numberProp,
  optionalString,
  requireString,
  schemaObject,
  stringProp,
  stringList,
} from "./args.js";
import { fail, ok, type ToolContext, tool } from "./registry.js";
import {
  listEvents,
  readEvent,
  findFreeslots,
} from "../api/calendar-api.js";

export function calendarReadTools(ctx: ToolContext) {
  return [
    tool(
      "list_events",
      "List calendar events in a window around now, including recurrences. Read-only.",
      schemaObject(
        {
          days_ahead: numberProp("days in the future (default 7)", { default: 7, minimum: 0, maximum: 365 }),
          days_back: numberProp("days in the past (default 0)", { default: 0, minimum: 0, maximum: 365 }),
          limit: numberProp("maximum events (default 50, max 200)", { default: 50, minimum: 1, maximum: 200 }),
          calendar: stringProp("optional calendar name"),
        },
        [],
      ),
      async (args) => {
        const daysAhead = integer(args, "days_ahead", 7, 0, 365);
        const daysBack = integer(args, "days_back", 0, 0, 365);
        const limit = integer(args, "limit", 50, 1, 200);

        const res = await listEvents({ daysAhead, daysBack, limit });
        if (!res.ok) return fail(res.error.code, res.error.message);

        return ok({
          count: res.value.length,
          events: res.value,
        });
      },
    ),

    tool(
      "read_event",
      "Read one calendar event by ID. Body, attendees, times and status.",
      schemaObject(
        {
          entry_id: stringProp("event ID"),
          max_body_bytes: numberProp("maximum bytes for body (default 50000)"),
        },
        ["entry_id"],
      ),
      async (args) => {
        const entryId = requireString(args, "entry_id");
        const maxBodyBytes = integer(args, "max_body_bytes", 50000, 0, 500000);

        const res = await readEvent({ entryId, maxBodyBytes });
        if (!res.ok) return fail(res.error.code, res.error.message);
        return ok(res.value);
      },
    ),

    tool(
      "find_freeslots",
      "Find free time slots on your primary calendar within upcoming days.",
      schemaObject(
        {
          duration_minutes: numberProp("duration of slot in minutes (default 30)", { default: 30, minimum: 5, maximum: 480 }),
          days_ahead: numberProp("days to scan ahead (default 7)", { default: 7, minimum: 1, maximum: 90 }),
          limit: numberProp("maximum slots to return (default 10)", { default: 10, minimum: 1, maximum: 50 }),
        },
        [],
      ),
      async (args) => {
        const durationMinutes = integer(args, "duration_minutes", 30, 5, 480);
        const daysAhead = integer(args, "days_ahead", 7, 1, 90);
        const limit = integer(args, "limit", 10, 1, 50);

        const res = await findFreeslots({ durationMinutes, daysAhead, limit });
        if (!res.ok) return fail(res.error.code, res.error.message);

        return ok({
          duration_minutes: durationMinutes,
          days_ahead: daysAhead,
          slots: res.value,
        });
      },
    ),

    tool(
      "find_freeslots_multi",
      "Find overlapping free time slots for yourself and multiple attendees.",
      schemaObject(
        {
          attendees: stringProp("comma-separated attendee email addresses"),
          duration_minutes: numberProp("duration of slot in minutes (default 30)", { default: 30, minimum: 5, maximum: 480 }),
          days_ahead: numberProp("days to scan ahead (default 7)", { default: 7, minimum: 1, maximum: 90 }),
          limit: numberProp("maximum slots to return (default 10)", { default: 10, minimum: 1, maximum: 50 }),
        },
        ["attendees"],
      ),
      async (args) => {
        const attendeesRaw = requireString(args, "attendees");
        const attendees = attendeesRaw.split(/[,;]/).map(s => s.trim()).filter(Boolean);
        const durationMinutes = integer(args, "duration_minutes", 30, 5, 480);
        const daysAhead = integer(args, "days_ahead", 7, 1, 90);
        const limit = integer(args, "limit", 10, 1, 50);

        const res = await findFreeslots({ attendees, durationMinutes, daysAhead, limit });
        if (!res.ok) return fail(res.error.code, res.error.message);

        return ok({
          attendees,
          duration_minutes: durationMinutes,
          days_ahead: daysAhead,
          slots: res.value,
        });
      },
    ),
  ];
}
