package tools

import (
	"github.com/t128n/msoutlook-mcp/internal/api"
)

func MailWriteTools(ctx ToolContext) []ToolDefinition {
	return []ToolDefinition{
		Tool(
			"create_draft",
			"Create a draft in Outlook's Drafts folder. Never sends.",
			SchemaObject(map[string]any{
				"to":           StringProp("recipient(s), separated by ',' or ';'"),
				"subject":      StringProp("mail subject"),
				"body":         StringProp("body, plain text or HTML"),
				"cc":           StringProp("optional Cc recipients"),
				"bcc":          StringProp("optional Bcc recipients"),
				"html":         BooleanProp("interpret body as HTML", map[string]any{"default": false}),
				"attachments":  ArrayProp("absolute paths to local files"),
				"from_mailbox": StringProp("optional shared mailbox SMTP address"),
			}, []string{"to", "subject", "body"}),
			func(args map[string]any) ToolResponse {
				to := splitRecipients(RequireString(args, "to"))
				cc := splitRecipients(OptionalString(args, "cc"))
				bcc := splitRecipients(OptionalString(args, "bcc"))
				subject := RequireString(args, "subject")
				body := RequireString(args, "body")
				html := Boolean(args, "html", false)
				attachments := StringList(args, "attachments")
				fromMailbox := OptionalString(args, "from_mailbox")
				if err := api.ValidateAttachmentFiles(attachments); err != nil {
					panic(&ToolArgumentError{Message: err.Message})
				}
				res := api.CreateDraft(api.CreateDraftOptions{
					To:          to,
					Cc:          cc,
					Bcc:         bcc,
					Subject:     subject,
					Body:        body,
					HTML:        html,
					Attachments: attachments,
					FromMailbox: fromMailbox,
				})
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{
					"ok":            true,
					"entry_id":      res.Value["entry_id"],
					"to":            to,
					"cc":            cc,
					"bcc":           bcc,
					"subject":       subject,
					"drafts_folder": "Drafts",
				})
			},
		),
		Tool(
			"send_draft",
			"Send an existing draft. Requires confirm=true and allow-send enabled.",
			SchemaObject(map[string]any{
				"entry_id":     StringProp("message ID of draft"),
				"from_mailbox": StringProp("optional shared mailbox SMTP address containing the draft"),
				"confirm":      BooleanProp("must be true to send", map[string]any{"default": false}),
			}, []string{"entry_id"}),
			func(args map[string]any) ToolResponse {
				entryID := RequireString(args, "entry_id")
				fromMailbox := OptionalString(args, "from_mailbox")
				confirmed := Boolean(args, "confirm", false)
				if !confirmed {
					return confirmRequired("send_draft")
				}
				if blocked := sendAllowed(ctx.Guardrails); blocked != nil {
					return *blocked
				}
				res := api.SendDraft(entryID, fromMailbox)
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{"ok": true, "entry_id": entryID, "sent": true})
			},
		),
		Tool(
			"reply_mail",
			"Reply to a mail. By default creates a draft. Direct sending requires confirm=true and allow-send.",
			SchemaObject(map[string]any{
				"entry_id":  StringProp("message ID to reply to"),
				"body":      StringProp("reply message body"),
				"reply_all": BooleanProp("reply to all recipients", map[string]any{"default": false}),
				"html":      BooleanProp("interpret body as HTML", map[string]any{"default": false}),
				"send":      BooleanProp("send immediately instead of drafting", map[string]any{"default": false}),
				"confirm":   BooleanProp("must be true if send=true", map[string]any{"default": false}),
			}, []string{"entry_id", "body"}),
			func(args map[string]any) ToolResponse {
				entryID := RequireString(args, "entry_id")
				body := RequireString(args, "body")
				replyAll := Boolean(args, "reply_all", false)
				html := Boolean(args, "html", false)
				send := Boolean(args, "send", false)
				confirmed := Boolean(args, "confirm", false)
				if send {
					if !confirmed {
						return confirmRequired("reply_mail")
					}
					if blocked := sendAllowed(ctx.Guardrails); blocked != nil {
						return *blocked
					}
				}
				res := api.ReplyMail(api.ReplyMailOptions{EntryID: entryID, Body: body, ReplyAll: replyAll, HTML: html, Send: send})
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{
					"ok":       true,
					"entry_id": res.Value["entry_id"],
					"sent":     res.Value["sent"],
				})
			},
		),
		Tool(
			"move_mail",
			"Move a mail to another folder. Requires confirm=true.",
			SchemaObject(map[string]any{
				"entry_id": StringProp("message ID to move"),
				"folder":   StringProp("destination folder name or ID"),
				"confirm":  BooleanProp("must be true to apply move", map[string]any{"default": false}),
			}, []string{"entry_id", "folder"}),
			func(args map[string]any) ToolResponse {
				entryID := RequireString(args, "entry_id")
				folder := RequireString(args, "folder")
				confirmed := Boolean(args, "confirm", false)
				if !confirmed {
					return confirmRequired("move_mail")
				}
				res := api.MoveMail(entryID, folder)
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{"ok": true, "entry_id": entryID, "destination_folder": folder})
			},
		),
		Tool(
			"mark_read",
			"Mark a mail as read or unread. Requires confirm=true.",
			SchemaObject(map[string]any{
				"entry_id": StringProp("message ID"),
				"unread":   BooleanProp("true to mark as unread, false to mark as read", map[string]any{"default": false}),
				"confirm":  BooleanProp("must be true to update status", map[string]any{"default": false}),
			}, []string{"entry_id"}),
			func(args map[string]any) ToolResponse {
				entryID := RequireString(args, "entry_id")
				unread := Boolean(args, "unread", false)
				confirmed := Boolean(args, "confirm", false)
				if !confirmed {
					return confirmRequired("mark_read")
				}
				res := api.MarkRead(entryID, unread)
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{"ok": true, "entry_id": entryID, "is_read": !unread})
			},
		),
		Tool(
			"flag_mail",
			"Flag or unflag a mail. Requires confirm=true.",
			SchemaObject(map[string]any{
				"entry_id":    StringProp("message ID"),
				"flag_status": StringProp("status: 'flagged', 'complete', or 'notFlagged'", map[string]any{"enum": []string{"flagged", "complete", "notFlagged"}, "default": "flagged"}),
				"confirm":     BooleanProp("must be true to update flag", map[string]any{"default": false}),
			}, []string{"entry_id"}),
			func(args map[string]any) ToolResponse {
				entryID := RequireString(args, "entry_id")
				flagStatus := OneOf(args, "flag_status", []string{"flagged", "complete", "notFlagged"}, "flagged")
				confirmed := Boolean(args, "confirm", false)
				if !confirmed {
					return confirmRequired("flag_mail")
				}
				res := api.FlagMail(entryID, flagStatus)
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{"ok": true, "entry_id": entryID, "flag_status": flagStatus})
			},
		),
		Tool(
			"delete_mail",
			"Delete a mail by moving it to Deleted Items, or permanently. Requires confirm=true.",
			SchemaObject(map[string]any{
				"entry_id":  StringProp("message ID to delete"),
				"permanent": BooleanProp("permanently delete instead of moving to Deleted Items", map[string]any{"default": false}),
				"confirm":   BooleanProp("must be true to delete", map[string]any{"default": false}),
			}, []string{"entry_id"}),
			func(args map[string]any) ToolResponse {
				entryID := RequireString(args, "entry_id")
				permanent := Boolean(args, "permanent", false)
				confirmed := Boolean(args, "confirm", false)
				if !confirmed {
					return confirmRequired("delete_mail")
				}
				res := api.DeleteMail(entryID, permanent)
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{"ok": true, "entry_id": entryID, "permanent": permanent})
			},
		),
		Tool(
			"update_draft",
			"Update fields of an existing draft. Requires confirm=true.",
			SchemaObject(map[string]any{
				"entry_id":     StringProp("message ID of the draft"),
				"from_mailbox": StringProp("optional shared mailbox SMTP address"),
				"to":           StringProp("recipient(s), separated by ',' or ';'"),
				"subject":      StringProp("mail subject"),
				"body":         StringProp("body, plain text or HTML"),
				"cc":           StringProp("optional Cc recipients"),
				"bcc":          StringProp("optional Bcc recipients"),
				"html":         BooleanProp("interpret body as HTML", map[string]any{"default": false}),
				"confirm":      BooleanProp("must be true to update the draft", map[string]any{"default": false}),
			}, []string{"entry_id"}),
			func(args map[string]any) ToolResponse {
				entryID := RequireString(args, "entry_id")
				fromMailbox := OptionalString(args, "from_mailbox")
				options := api.UpdateDraftOptions{
					EntryID:     entryID,
					FromMailbox: fromMailbox,
					HTML:        Boolean(args, "html", false),
				}
				if argProvided(args, "to") {
					options.HasTo = true
					options.To = splitRecipients(OptionalString(args, "to"))
				}
				if argProvided(args, "cc") {
					options.HasCc = true
					options.Cc = splitRecipients(OptionalString(args, "cc"))
				}
				if argProvided(args, "bcc") {
					options.HasBcc = true
					options.Bcc = splitRecipients(OptionalString(args, "bcc"))
				}
				if argProvided(args, "subject") {
					subject := OptionalString(args, "subject")
					options.Subject = &subject
				}
				if argProvided(args, "body") {
					body := OptionalString(args, "body")
					options.Body = &body
				}
				if !options.HasTo && !options.HasCc && !options.HasBcc && options.Subject == nil && options.Body == nil {
					panic(&ToolArgumentError{Message: "update_draft requires at least one of: to, subject, body, cc, bcc, html"})
				}
				confirmed := Boolean(args, "confirm", false)
				if !confirmed {
					return confirmRequired("update_draft")
				}
				res := api.UpdateDraft(options)
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{"ok": true, "entry_id": entryID, "updated": true})
			},
		),
		Tool(
			"delete_draft",
			"Delete an existing draft. Requires confirm=true.",
			SchemaObject(map[string]any{
				"entry_id":     StringProp("message ID of the draft"),
				"from_mailbox": StringProp("optional shared mailbox SMTP address"),
				"confirm":      BooleanProp("must be true to delete the draft", map[string]any{"default": false}),
			}, []string{"entry_id"}),
			func(args map[string]any) ToolResponse {
				entryID := RequireString(args, "entry_id")
				fromMailbox := OptionalString(args, "from_mailbox")
				confirmed := Boolean(args, "confirm", false)
				if !confirmed {
					return confirmRequired("delete_draft")
				}
				res := api.DeleteDraft(entryID, fromMailbox)
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{"ok": true, "entry_id": entryID, "deleted": true})
			},
		),
		Tool(
			"forward_mail",
			"Forward a mail. Creates a draft by default; send=true requires confirm=true and allow-send.",
			SchemaObject(map[string]any{
				"entry_id": StringProp("message ID to forward"),
				"to":       StringProp("recipient(s), separated by ',' or ';'"),
				"body":     StringProp("optional comment to include in the forward"),
				"send":     BooleanProp("send immediately instead of creating a draft", map[string]any{"default": false}),
				"confirm":  BooleanProp("must be true if send=true", map[string]any{"default": false}),
			}, []string{"entry_id", "to"}),
			func(args map[string]any) ToolResponse {
				entryID := RequireString(args, "entry_id")
				to := splitRecipients(RequireString(args, "to"))
				if len(to) == 0 {
					panic(&ToolArgumentError{Message: "to must contain at least one recipient"})
				}
				body := OptionalString(args, "body")
				send := Boolean(args, "send", false)
				confirmed := Boolean(args, "confirm", false)
				if send {
					if !confirmed {
						return confirmRequired("forward_mail")
					}
					if blocked := sendAllowed(ctx.Guardrails); blocked != nil {
						return *blocked
					}
				}
				res := api.ForwardMail(api.ForwardMailOptions{EntryID: entryID, To: to, Body: body, Send: send})
				if !res.OK {
					return Fail(string(res.Err.Code), res.Err.Message)
				}
				return OK(map[string]any{
					"ok":       true,
					"entry_id": res.Value["entry_id"],
					"sent":     res.Value["sent"],
				})
			},
		),
	}
}

func argProvided(args map[string]any, key string) bool {
	value, exists := args[key]
	return exists && value != nil
}
