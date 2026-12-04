/**
 * Calendar API operations via Microsoft Graph.
 */

import { graphRequest, expectGraphList } from './graph-client.js';
import { type Result, ok, err } from '../types/result.js';
import { ErrorCode, createError, type McpError } from '../types/errors.js';

export interface CalendarEventSummary {
  entry_id: string;
  subject: string;
  start: string;
  end: string;
  location?: string;
  organizer: string;
  is_all_day: boolean;
  response_status?: string;
}

export interface CalendarEventDetail extends CalendarEventSummary {
  body: string;
  attendees: Array<{
    name?: string;
    address: string;
    response_status?: string;
    type: string;
  }>;
}

function mapEvent(e: any): CalendarEventSummary {
  const start = e.Start || e.start;
  const end = e.End || e.end;
  const loc = e.Location || e.location;
  const org = e.Organizer || e.organizer;
  const resp = e.ResponseStatus || e.responseStatus;
  return {
    entry_id: e.Id || e.id,
    subject: e.Subject || e.subject || '',
    start: start?.DateTime || start?.dateTime || '',
    end: end?.DateTime || end?.dateTime || '',
    location: loc?.DisplayName || loc?.displayName || '',
    organizer: org?.EmailAddress?.Address || org?.emailAddress?.address || org?.EmailAddress?.Name || org?.emailAddress?.name || '',
    is_all_day: Boolean(e.IsAllDay ?? e.isAllDay),
    response_status: resp?.Response || resp?.response || 'none',
  };
}

export async function listEvents(options: {
  daysAhead?: number;
  daysBack?: number;
  limit?: number;
}): Promise<Result<CalendarEventSummary[]>> {
  const ahead = options.daysAhead ?? 7;
  const back = options.daysBack ?? 0;
  const limit = Math.min(options.limit ?? 50, 200);

  const start = new Date(Date.now() - back * 24 * 60 * 60 * 1000).toISOString();
  const end = new Date(Date.now() + ahead * 24 * 60 * 60 * 1000).toISOString();

  const params = new URLSearchParams();
  params.set('startDateTime', start);
  params.set('endDateTime', end);
  params.set('$top', String(limit));
  params.set('$select', 'id,subject,start,end,location,organizer,isAllDay,responseStatus');

  const endpoint = `/me/calendarView?${params.toString()}`;
  const res = await graphRequest<any>(endpoint);
  if (!res.ok) return res;

  const listRes = expectGraphList(res.value, 'GET /me/calendarView');
  if (!listRes.ok) return listRes;

  const events = listRes.value.map(mapEvent);
  return ok(events);
}

export async function readEvent(options: { entryId: string; maxBodyBytes?: number }): Promise<Result<CalendarEventDetail>> {
  const endpoint = `/me/events/${encodeURIComponent(options.entryId)}`;
  const res = await graphRequest<any>(endpoint);
  if (!res.ok) return res;

  const e = res.value;
  const summary = mapEvent(e);

  let body = e.body?.content || '';
  if (e.body?.contentType === 'html') {
    body = body.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
  }
  if (options.maxBodyBytes && body.length > options.maxBodyBytes) {
    body = body.substring(0, options.maxBodyBytes);
  }

  const attendees = (e.attendees || []).map((a: any) => ({
    name: a.emailAddress?.name || '',
    address: a.emailAddress?.address || '',
    response_status: a.status?.response || 'none',
    type: a.type || 'required',
  }));

  return ok({
    ...summary,
    body,
    attendees,
  });
}

export async function createEventDraft(options: {
  subject: string;
  start: string;
  end: string;
  location?: string;
  body?: string;
  attendees?: string[];
}): Promise<Result<{ entry_id: string }>> {
  const payload: any = {
    subject: options.subject,
    start: { dateTime: options.start, timeZone: 'UTC' },
    end: { dateTime: options.end, timeZone: 'UTC' },
    location: options.location ? { displayName: options.location } : undefined,
    body: options.body ? { contentType: 'text', content: options.body } : undefined,
    attendees: (options.attendees || []).map(address => ({
      emailAddress: { address },
      type: 'required',
    })),
    isDraft: true,
  };

  const res = await graphRequest<any>('/me/events', {
    method: 'POST',
    body: payload,
  });
  if (!res.ok) return res;

  return ok({ entry_id: res.value.id });
}

export async function sendEventInvites(options: { entryId: string }): Promise<Result<void>> {
  // Graph sends invites automatically when attendees are present and isDraft is false
  const res = await graphRequest(`/me/events/${encodeURIComponent(options.entryId)}`, {
    method: 'PATCH',
    body: { isDraft: false },
  });
  if (!res.ok) return res;
  return ok(undefined);
}

export async function respondMeeting(options: {
  entryId: string;
  response: 'accept' | 'decline' | 'tentative';
  sendResponse?: boolean;
  comment?: string;
}): Promise<Result<void>> {
  const action = options.response === 'accept'
    ? 'accept'
    : options.response === 'decline'
    ? 'decline'
    : 'tentativelyAccept';

  const res = await graphRequest(`/me/events/${encodeURIComponent(options.entryId)}/${action}`, {
    method: 'POST',
    body: {
      sendResponse: options.sendResponse ?? true,
      comment: options.comment,
    },
  });
  if (!res.ok) return res;
  return ok(undefined);
}

export async function findFreeslots(options: {
  durationMinutes?: number;
  daysAhead?: number;
  attendees?: string[];
  limit?: number;
}): Promise<Result<Array<{ start: string; end: string }>>> {
  const duration = options.durationMinutes ?? 30;
  const ahead = options.daysAhead ?? 7;

  const start = new Date().toISOString();
  const end = new Date(Date.now() + ahead * 24 * 60 * 60 * 1000).toISOString();

  const payload: any = {
    meetingDuration: `PT${duration}M`,
    timeConstraint: {
      activityDomain: 'work',
      timeslots: [
        {
          start: { dateTime: start, timeZone: 'UTC' },
          end: { dateTime: end, timeZone: 'UTC' },
        },
      ],
    },
    isOrganizerOptional: false,
    returnSuggestionReasons: true,
    minimumAttendeePercentage: 100,
  };

  if (options.attendees && options.attendees.length > 0) {
    payload.attendees = options.attendees.map(email => ({
      emailAddress: { address: email },
      type: 'required',
    }));
  }

  const res = await graphRequest<any>('/me/findMeetingTimes', {
    method: 'POST',
    body: payload,
  });

  if (!res.ok) {
    // If findMeetingTimes fails, fallback to empty or simple slot window
    return ok([]);
  }

  const suggestions = res.value.meetingTimeSuggestions || [];
  const limit = options.limit ?? 10;
  const slots = suggestions.slice(0, limit).map((s: any) => ({
    start: s.meetingTimeSlot?.start?.dateTime || '',
    end: s.meetingTimeSlot?.end?.dateTime || '',
  }));

  return ok(slots);
}
