package tools

import (
	"strings"

	"github.com/t128n/msoutlook-mcp/internal/api"
)

func CalendarWriteTools(ctx ToolContext) []ToolDefinition {
	return []ToolDefinition{
		Tool(
			"create_event_draft",
			"Create a draft calendar event. Does not send invitations.",
			SchemaObject(map[string]any{
				"subject":   StringProp("event subject"),
				"start":     StringProp("start time in ISO 8601 format"),
				"end":       StringProp("end time in ISO 8601 format"),
				"location":  StringProp("optional location"),
				"body":      StringProp("optional body/description"),
				"attendees": StringProp("comma-separated attendee emails"),
			}, []string{"subject", "start", "end"}),
			func(args map[string]any) ToolResponse {
				subject := RequireString(args, "subject")
				start := RequireString(args, "start")
				end := RequireString(args, "end")
				location := OptionalString(args, "location")
				body := OptionalString(args, "body")
				attendeesRaw := OptionalString(args, "attendees")
				var attendees []string
				if attendeesRaw != "" {
					attendees = splitCommaSemicolon(attendeesRaw)
				}
				res := api.CreateEventDraft(api.CreateEventDraftOptions{
					Subject:   subject,
					Start:     start,
					End:       end,
					Location:  location,
					Body:      body,
					Attendees: attendees,
				})
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{"ok": true, "entry_id": res.Value["entry_id"]})
			},
		),
		Tool(
			"send_event_invites",
			"Send meeting invitations for an event. Requires confirm=true and allow-send.",
			SchemaObject(map[string]any{
				"entry_id": StringProp("entry ID"),
				"confirm":  BooleanProp("must be true to send invites", map[string]any{"default": false}),
			}, []string{"entry_id"}),
			func(args map[string]any) ToolResponse {
				entryID := RequireString(args, "entry_id")
				confirmed := Boolean(args, "confirm", false)
				if !confirmed {
					return confirmRequired("send_event_invites")
				}
				if blocked := sendAllowed(ctx.Guardrails); blocked != nil {
					return *blocked
				}
				res := api.SendEventInvites(entryID)
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{"ok": true, "entry_id": entryID, "invites_sent": true})
			},
		),
		Tool(
			"respond_meeting",
			"Respond to a meeting invitation (accept, decline, tentative). Requires confirm=true.",
			SchemaObject(map[string]any{
				"entry_id":      StringProp("entry ID"),
				"response":      StringProp("response: 'accept', 'decline', or 'tentative'", map[string]any{"enum": []string{"accept", "decline", "tentative"}}),
				"send_response": BooleanProp("send response email to organizer", map[string]any{"default": true}),
				"comment":       StringProp("optional comment to include in response"),
				"confirm":       BooleanProp("must be true to respond", map[string]any{"default": false}),
			}, []string{"entry_id", "response"}),
			func(args map[string]any) ToolResponse {
				entryID := RequireString(args, "entry_id")
				response := RequireOneOf(args, "response", []string{"accept", "decline", "tentative"})
				sendResponse := Boolean(args, "send_response", true)
				comment := OptionalString(args, "comment")
				confirmed := Boolean(args, "confirm", false)
				if !confirmed {
					return confirmRequired("respond_meeting")
				}
				if sendResponse {
					if blocked := sendAllowed(ctx.Guardrails); blocked != nil {
						return *blocked
					}
				}
				res := api.RespondMeeting(api.RespondMeetingOptions{
					EntryID:      entryID,
					Response:     response,
					SendResponse: &sendResponse,
					Comment:      comment,
				})
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{"ok": true, "entry_id": entryID, "response": response})
			},
		),
		Tool(
			"update_event",
			"Update fields of an existing calendar event. Requires confirm=true and allow-send.",
			SchemaObject(map[string]any{
				"entry_id":  StringProp("entry ID"),
				"subject":   StringProp("event subject"),
				"start":     StringProp("start time in ISO 8601 format"),
				"end":       StringProp("end time in ISO 8601 format"),
				"location":  StringProp("event location"),
				"body":      StringProp("event body/description"),
				"attendees": StringProp("comma-separated attendee emails"),
				"confirm":   BooleanProp("must be true to update the event", map[string]any{"default": false}),
			}, []string{"entry_id"}),
			func(args map[string]any) ToolResponse {
				entryID := RequireString(args, "entry_id")
				options := api.UpdateEventOptions{EntryID: entryID}
				if argProvided(args, "subject") {
					v := OptionalString(args, "subject")
					options.Subject = &v
				}
				if argProvided(args, "start") {
					v := OptionalString(args, "start")
					options.Start = &v
				}
				if argProvided(args, "end") {
					v := OptionalString(args, "end")
					options.End = &v
				}
				if argProvided(args, "location") {
					v := OptionalString(args, "location")
					options.Location = &v
				}
				if argProvided(args, "body") {
					v := OptionalString(args, "body")
					options.Body = &v
				}
				if argProvided(args, "attendees") {
					v := splitCommaSemicolon(OptionalString(args, "attendees"))
					options.Attendees = &v
				}
				if options.Subject == nil && options.Start == nil && options.End == nil && options.Location == nil && options.Body == nil && options.Attendees == nil {
					panic(&ToolArgumentError{Message: "update_event requires at least one of: subject, start, end, location, body, attendees"})
				}
				confirmed := Boolean(args, "confirm", false)
				if !confirmed {
					return confirmRequired("update_event")
				}
				if blocked := sendAllowed(ctx.Guardrails); blocked != nil {
					return *blocked
				}
				res := api.UpdateEvent(options)
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{"ok": true, "entry_id": entryID, "updated": true})
			},
		),
		Tool(
			"delete_event",
			"Delete a calendar event. Requires confirm=true and allow-send.",
			SchemaObject(map[string]any{
				"entry_id": StringProp("entry ID"),
				"confirm":  BooleanProp("must be true to delete the event", map[string]any{"default": false}),
			}, []string{"entry_id"}),
			func(args map[string]any) ToolResponse {
				entryID := RequireString(args, "entry_id")
				confirmed := Boolean(args, "confirm", false)
				if !confirmed {
					return confirmRequired("delete_event")
				}
				if blocked := sendAllowed(ctx.Guardrails); blocked != nil {
					return *blocked
				}
				res := api.DeleteEvent(entryID)
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{"ok": true, "entry_id": entryID, "deleted": true})
			},
		),
		Tool(
			"cancel_event",
			"Cancel a calendar event and notify attendees. Requires confirm=true and allow-send.",
			SchemaObject(map[string]any{
				"entry_id": StringProp("entry ID"),
				"comment":  StringProp("optional cancellation comment"),
				"confirm":  BooleanProp("must be true to cancel the event", map[string]any{"default": false}),
			}, []string{"entry_id"}),
			func(args map[string]any) ToolResponse {
				entryID := RequireString(args, "entry_id")
				comment := OptionalString(args, "comment")
				confirmed := Boolean(args, "confirm", false)
				if !confirmed {
					return confirmRequired("cancel_event")
				}
				if blocked := sendAllowed(ctx.Guardrails); blocked != nil {
					return *blocked
				}
				res := api.CancelEvent(api.CancelEventOptions{EntryID: entryID, Comment: comment})
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{"ok": true, "entry_id": entryID, "cancelled": true})
			},
		),
	}
}

func splitCommaSemicolon(value string) []string {
	parts := strings.FieldsFunc(value, func(r rune) bool { return r == ',' || r == ';' })
	out := make([]string, 0, len(parts))
	for _, part := range parts {
		if trimmed := strings.TrimSpace(part); trimmed != "" {
			out = append(out, trimmed)
		}
	}
	return out
}
