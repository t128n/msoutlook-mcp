package api

import (
	"encoding/base64"
	"fmt"
	"net/url"
	"os"
	"path/filepath"
	"strconv"
	"strings"

	"github.com/t128n/msoutlook-mcp/internal/types"
)

type MailRecipient struct {
	Name    string `json:"name,omitempty"`
	Address string `json:"address"`
}

type MailSummary struct {
	EntryID        string   `json:"entry_id"`
	Subject        string   `json:"subject"`
	SenderName     string   `json:"sender_name"`
	SenderAddress  string   `json:"sender_address"`
	To             []string `json:"to"`
	Cc             []string `json:"cc"`
	ReceivedTime   string   `json:"received_time"`
	HasAttachments bool     `json:"has_attachments"`
	IsRead         bool     `json:"is_read"`
	Importance     string   `json:"importance"`
	ConversationID string   `json:"conversation_id"`
}

func parseRecipient(r any) string {
	recipient, ok := r.(map[string]any)
	if !ok || recipient == nil {
		return ""
	}
	email := getMap(recipient, "EmailAddress", "emailAddress")
	return getString(email, "Address", "address", "Name", "name")
}

func mapRecipients(v any) []string {
	arr := asArray(v)
	out := make([]string, 0, len(arr))
	for _, r := range arr {
		if parsed := parseRecipient(r); parsed != "" {
			out = append(out, parsed)
		}
	}
	return out
}

func normalizeFlagStatus(msg map[string]any) string {
	flag := getMap(msg, "Flag", "flag")
	status := strings.ToLower(strings.TrimSpace(getString(flag, "FlagStatus", "flagStatus")))
	switch status {
	case "flagged":
		return "flagged"
	case "complete":
		return "complete"
	default:
		return "notFlagged"
	}
}

func mapGraphMessage(msg map[string]any) map[string]any {
	importance := strings.ToLower(getString(msg, "Importance", "importance"))
	if importance == "" {
		importance = "normal"
	}
	return map[string]any{
		"entry_id":        getString(msg, "Id", "id"),
		"subject":         getString(msg, "Subject", "subject"),
		"sender_name":     senderNameFor(msg),
		"sender_address":  senderAddressFor(msg),
		"to":              mapRecipients(getAny(msg, "ToRecipients", "toRecipients")),
		"cc":              mapRecipients(getAny(msg, "CcRecipients", "ccRecipients")),
		"received_time":   getString(msg, "ReceivedDateTime", "receivedDateTime"),
		"has_attachments": coalesceBool(msg, "HasAttachments", "hasAttachments"),
		"is_read":         coalesceBool(msg, "IsRead", "isRead"),
		"importance":      importance,
		"conversation_id": getString(msg, "ConversationId", "conversationId"),
		"flag_status":     normalizeFlagStatus(msg),
	}
}

// nestedChainField evaluates a?.P1?.C1 || a?.P2?.C1 || ... like the source expressions.
func nestedChainField(m map[string]any, parentKeys, childKeys []string) string {
	for _, parentKey := range parentKeys {
		parent := getMap(m, parentKey)
		if parent == nil {
			continue
		}
		if s := getString(parent, childKeys...); s != "" {
			return s
		}
	}
	return ""
}

// senderNameFor computes sender display name with the same fallback chain as sender_address.
func senderNameFor(msg map[string]any) string {
	from := getMap(msg, "From", "from", "Sender", "sender")
	return nestedChainField(from, []string{"EmailAddress", "emailAddress"}, []string{"Name", "name"})
}

func senderAddressFor(msg map[string]any) string {
	from := getMap(msg, "From", "from", "Sender", "sender")
	return nestedChainField(from, []string{"EmailAddress", "emailAddress"}, []string{"Address", "address"})
}

func mapGraphMessageFixed(msg map[string]any) map[string]any {
	return mapGraphMessage(msg)
}

func WhoAmI() types.Result[map[string]any] {
	userRes := GraphRequest("/me")
	if !userRes.OK {
		return types.Err[map[string]any](userRes.Err)
	}
	inboxRes := GraphRequest("/me/mailFolders/inbox")
	unread := float64(0)
	total := float64(0)
	if inboxRes.OK {
		if inboxMap, ok := inboxRes.Value.(map[string]any); ok {
			if v := coalesceNumber(inboxMap, "UnreadItemCount", "unreadItemCount"); v != nil {
				unread = asNumber(v)
			}
			if v := coalesceNumber(inboxMap, "TotalItemCount", "totalItemCount"); v != nil {
				total = asNumber(v)
			}
		}
	}
	userMap, _ := userRes.Value.(map[string]any)
	return types.Ok(map[string]any{
		"display_name": getString(userMap, "DisplayName", "displayName"),
		"email":        getString(userMap, "EmailAddress", "mail", "userPrincipalName"),
		"inbox_unread": unread,
		"inbox_total":  total,
	})
}

func mailboxPrefix(mailbox string) string {
	trimmed := strings.TrimSpace(mailbox)
	if trimmed == "" {
		return "/me"
	}
	return "/users/" + encodeURIComponent(trimmed)
}

func mapGraphFolder(f map[string]any, children []any, fallbackParentID string) map[string]any {
	parentID := getString(f, "parentFolderId", "ParentFolderId")
	if parentID == "" {
		parentID = fallbackParentID
	}
	return map[string]any{
		"id":           getString(f, "id", "Id"),
		"name":         getString(f, "displayName", "DisplayName"),
		"unread_count": coalesceNumber(f, "unreadItemCount", "UnreadItemCount"),
		"total_count":  coalesceNumber(f, "totalItemCount", "TotalItemCount"),
		"parent_id":    parentID,
		"children":     children,
	}
}

func fetchFolders(prefix, parentID string, remainingDepth int) types.Result[[]any] {
	selectFields := "$select=id,displayName,parentFolderId,unreadItemCount,totalItemCount"
	endpoint := prefix + "/mailFolders?$top=100&" + selectFields
	context := "GET " + prefix + "/mailFolders"
	if parentID != "" {
		endpoint = prefix + "/mailFolders/" + encodeURIComponent(parentID) + "/childFolders?$top=100&" + selectFields
		context = "GET " + prefix + "/mailFolders/{id}/childFolders"
	}
	res := GraphRequest(endpoint)
	if !res.OK {
		return types.Err[[]any](res.Err)
	}
	listRes := expectGraphList(res.Value, context)
	if !listRes.OK {
		return types.Err[[]any](listRes.Err)
	}
	folders := make([]any, 0, len(listRes.Value))
	for _, raw := range listRes.Value {
		f, _ := raw.(map[string]any)
		children := []any{}
		if remainingDepth > 1 {
			childID := getString(f, "id", "Id")
			if childID != "" {
				childRes := fetchFolders(prefix, childID, remainingDepth-1)
				if !childRes.OK {
					return types.Err[[]any](childRes.Err)
				}
				children = childRes.Value
			}
		}
		folders = append(folders, mapGraphFolder(f, children, parentID))
	}
	return types.Ok(folders)
}

type ListFoldersOptions struct {
	MaxDepth int
	Mailbox  string
}

func ListFolders(options ListFoldersOptions) types.Result[[]any] {
	maxDepth := options.MaxDepth
	if maxDepth <= 0 {
		maxDepth = 3
	}
	if maxDepth > 6 {
		maxDepth = 6
	}
	return fetchFolders(mailboxPrefix(options.Mailbox), "", maxDepth)
}

type ListMailOptions struct {
	Folder     string
	Limit      int
	UnreadOnly bool
	SinceISO   string
	Sort       string
	Cursor     string
	Mailbox    string
}

func ValidateSkipCursor(cursor string) bool {
	if cursor == "" {
		return true
	}
	for _, r := range cursor {
		if r < '0' || r > '9' {
			return false
		}
	}
	_, err := strconv.Atoi(cursor)
	return err == nil
}

func ListMail(options ListMailOptions) types.Result[map[string]any] {
	limit := options.Limit
	if limit == 0 {
		limit = 20
	}
	if limit > 100 {
		limit = 100
	}
	skip := 0
	if options.Cursor != "" {
		if !ValidateSkipCursor(options.Cursor) {
			return types.Err[map[string]any](types.CreateError(types.InvalidInput, "cursor must be a non-negative integer."))
		}
		parsed, err := strconv.Atoi(options.Cursor)
		if err != nil {
			return types.Err[map[string]any](types.CreateError(types.InvalidInput, "cursor must be a non-negative integer."))
		}
		skip = parsed
	}
	folder := "inbox"
	if options.Folder != "" && strings.ToLower(options.Folder) != "inbox" {
		folder = options.Folder
	}
	orderBy := "receivedDateTime desc"
	if options.Sort == "oldest" {
		orderBy = "receivedDateTime asc"
	}
	filters := make([]string, 0)
	if options.UnreadOnly {
		filters = append(filters, "isRead eq false")
	}
	if options.SinceISO != "" {
		filters = append(filters, "receivedDateTime ge "+options.SinceISO)
	}
	pairs := []queryPair{
		{"$top", fmt.Sprintf("%d", limit+1)},
		{"$select", "id,subject,from,sender,toRecipients,ccRecipients,hasAttachments,isRead,receivedDateTime,importance,conversationId,flag"},
		{"$orderby", orderBy},
	}
	if len(filters) > 0 {
		pairs = append(pairs, queryPair{"$filter", strings.Join(filters, " and ")})
	}
	if options.Cursor != "" {
		pairs = append(pairs, queryPair{"$skip", strconv.Itoa(skip)})
	}
	endpoint := mailboxPrefix(options.Mailbox) + "/mailFolders/" + encodeURIComponent(folder) + "/messages?" + buildQuery(pairs...)
	res := GraphRequest(endpoint)
	if !res.OK {
		return types.Err[map[string]any](res.Err)
	}
	rawMap, _ := res.Value.(map[string]any)
	rawItems := asArray(rawMap["value"])
	hasMore := len(rawItems) > limit
	if hasMore {
		rawItems = rawItems[:limit]
	}
	items := make([]any, 0, len(rawItems))
	for _, raw := range rawItems {
		msg, _ := raw.(map[string]any)
		items = append(items, mapGraphMessageFixed(msg))
	}
	result := map[string]any{"items": items}
	if hasMore {
		result["next_cursor"] = strconv.Itoa(skip + limit)
	}
	return types.Ok(result)
}

type ReadMailOptions struct {
	EntryID      string
	IncludeHTML  bool
	MaxBodyBytes int
	Attachments  string
}

func ReadMail(options ReadMailOptions) types.Result[map[string]any] {
	endpoint := "/me/messages/" + encodeURIComponent(options.EntryID) + "?$expand=attachments"
	res := GraphRequest(endpoint)
	if !res.OK {
		return types.Err[map[string]any](res.Err)
	}
	msg, _ := res.Value.(map[string]any)
	summary := mapGraphMessageFixed(msg)
	bodyObj := getMap(msg, "Body", "body")
	body := getString(bodyObj, "Content", "content")
	contentType := strings.ToLower(getString(bodyObj, "ContentType", "contentType"))
	if contentType == "html" && !options.IncludeHTML {
		body = stripHTML(body)
	}
	if options.MaxBodyBytes != 0 && jsLength(body) > options.MaxBodyBytes {
		body = jsSubstring(body, options.MaxBodyBytes)
	}
	attachmentsMode := options.Attachments
	if attachmentsMode == "" {
		attachmentsMode = "metadata"
	}
	rawAttachments := asArray(getAny(msg, "Attachments", "attachments"))
	attachments := make([]any, 0, len(rawAttachments))
	for _, raw := range rawAttachments {
		att, _ := raw.(map[string]any)
		item := map[string]any{
			"is_inline": coalesceBool(att, "IsInline", "isInline"),
		}
		if v := firstTruthyValue(att, "Id", "id"); v != nil {
			item["id"] = v
		}
		if v := firstTruthyValue(att, "Name", "name"); v != nil {
			item["name"] = v
		}
		if v := firstTruthyValue(att, "Size", "size"); v != nil {
			item["size"] = v
		}
		if v := firstTruthyValue(att, "ContentType", "contentType"); v != nil {
			item["content_type"] = v
		}
		contentBytes := getString(att, "ContentBytes", "contentBytes")
		if attachmentsMode == "base64" && contentBytes != "" {
			item["data_base64"] = contentBytes
		}
		attachments = append(attachments, item)
	}
	out := map[string]any{}
	for k, v := range summary {
		out[k] = v
	}
	out["body"] = body
	if options.IncludeHTML && contentType == "html" {
		if raw := getString(bodyObj, "Content", "content"); raw != "" {
			out["body_html"] = raw
		}
	}
	out["bcc"] = mapRecipients(getAny(msg, "BccRecipients", "bccRecipients"))
	out["attachments"] = attachments
	return types.Ok(out)
}

type SearchMailOptions struct {
	Query  string
	Folder string
	Limit  int
	Cursor string
}

func ValidateCursorURL(raw string) error {
	if raw == "" {
		return nil
	}
	if raw != strings.TrimSpace(raw) {
		return fmt.Errorf("cursor must be an HTTPS URL on graph.microsoft.com or outlook.office.com.")
	}
	u, err := url.Parse(raw)
	if err != nil || u.Scheme != "https" || u.Host == "" || u.User != nil || u.Port() != "" {
		return fmt.Errorf("cursor must be an HTTPS URL on graph.microsoft.com or outlook.office.com.")
	}
	host := strings.ToLower(u.Hostname())
	allowed := host == "graph.microsoft.com" || strings.HasSuffix(host, ".graph.microsoft.com") ||
		host == "outlook.office.com" || strings.HasSuffix(host, ".outlook.office.com")
	if !allowed {
		return fmt.Errorf("cursor must be an HTTPS URL on graph.microsoft.com or outlook.office.com.")
	}
	return nil
}

func SearchMail(options SearchMailOptions) types.Result[map[string]any] {
	limit := options.Limit
	if limit == 0 {
		limit = 20
	}
	if limit > 100 {
		limit = 100
	}
	var requestPath string
	if options.Cursor != "" {
		if err := ValidateCursorURL(options.Cursor); err != nil {
			return types.Err[map[string]any](types.CreateError(types.InvalidInput, err.Error()))
		}
		requestPath = options.Cursor
	} else {
		endpoint := "/me/messages"
		if folder := strings.TrimSpace(options.Folder); folder != "" {
			endpoint = "/me/mailFolders/" + encodeURIComponent(folder) + "/messages"
		}
		query := buildQuery(
			queryPair{"$top", fmt.Sprintf("%d", limit)},
			queryPair{"$search", `"` + options.Query + `"`},
			queryPair{"$select", "id,subject,from,sender,toRecipients,ccRecipients,hasAttachments,isRead,receivedDateTime,importance,conversationId,flag"},
		)
		requestPath = endpoint + "?" + query
	}
	res := GraphRequest(requestPath)
	if !res.OK {
		return types.Err[map[string]any](res.Err)
	}
	rawMap, _ := res.Value.(map[string]any)
	rawItems := asArray(rawMap["value"])
	items := make([]any, 0, len(rawItems))
	for _, raw := range rawItems {
		msg, _ := raw.(map[string]any)
		items = append(items, mapGraphMessageFixed(msg))
	}
	out := map[string]any{"items": items}
	if next := getString(rawMap, "@odata.nextLink"); next != "" {
		out["next_cursor"] = next
	}
	return types.Ok(out)
}

type DownloadAttachmentOptions struct {
	EntryID string
	Index   int
	DestDir string
}

func safeAttachmentFilename(raw string, index int) (string, *types.McpError) {
	name := strings.TrimSpace(raw)
	if name == "" {
		return fmt.Sprintf("attachment_%d", index), nil
	}
	if name == "." || name == ".." || strings.ContainsAny(name, "/\\\x00") {
		return "", types.CreateError(types.InvalidInput, fmt.Sprintf("Unsafe attachment filename %q.", raw))
	}
	return name, nil
}

func DownloadAttachment(options DownloadAttachmentOptions) types.Result[map[string]any] {
	endpoint := "/me/messages/" + encodeURIComponent(options.EntryID) + "/attachments"
	res := GraphRequest(endpoint)
	if !res.OK {
		return types.Err[map[string]any](res.Err)
	}
	rawMap, _ := res.Value.(map[string]any)
	attachments := asArray(rawMap["value"])
	var att map[string]any
	if options.Index >= 0 && options.Index < len(attachments) {
		att, _ = attachments[options.Index].(map[string]any)
	}
	if att == nil {
		return types.Err[map[string]any](types.CreateError(types.NotFound, fmt.Sprintf("Attachment index %d not found.", options.Index)))
	}
	contentBytes := getString(att, "contentBytes", "ContentBytes")
	if contentBytes == "" {
		return types.Err[map[string]any](types.CreateError(types.APIError, "Attachment has no raw bytes content."))
	}
	name, nameErr := safeAttachmentFilename(getString(att, "name", "Name"), options.Index)
	if nameErr != nil {
		return types.Err[map[string]any](nameErr)
	}
	destDir, err := filepath.Abs(options.DestDir)
	if err != nil {
		return types.Err[map[string]any](types.CreateError(types.Unknown, err.Error()))
	}
	destDir = filepath.Clean(destDir)
	filePath := filepath.Join(destDir, name)
	rel, err := filepath.Rel(destDir, filePath)
	if err != nil || rel == "." || rel == ".." || strings.HasPrefix(rel, ".."+string(os.PathSeparator)) || filepath.IsAbs(rel) {
		return types.Err[map[string]any](types.CreateError(types.InvalidInput, fmt.Sprintf("Unsafe attachment filename %q.", name)))
	}
	if err := os.MkdirAll(destDir, 0o755); err != nil {
		return types.Err[map[string]any](types.CreateError(types.Unknown, err.Error()))
	}
	decoded, err := base64.StdEncoding.DecodeString(contentBytes)
	if err != nil {
		decoded, _ = base64.RawStdEncoding.DecodeString(contentBytes)
	}
	if err := os.WriteFile(filePath, decoded, 0o644); err != nil {
		return types.Err[map[string]any](types.CreateError(types.Unknown, err.Error()))
	}
	return types.Ok(map[string]any{
		"path": filePath,
		"name": name,
		"size": firstTruthyValue(att, "size", "Size"),
	})
}

type CreateDraftOptions struct {
	To          []string
	Subject     string
	Body        string
	Cc          []string
	Bcc         []string
	HTML        bool
	Attachments []string
	FromMailbox string
}

func recipientsPayload(addresses []string) []any {
	out := make([]any, 0, len(addresses))
	for _, address := range addresses {
		out = append(out, map[string]any{"emailAddress": map[string]any{"address": address}})
	}
	return out
}

func readAttachmentFile(path string) ([]byte, *types.McpError) {
	info, err := os.Stat(path)
	if err != nil {
		return nil, types.CreateError(types.InvalidInput, fmt.Sprintf("Attachment file %q cannot be read: %v", path, err))
	}
	if !info.Mode().IsRegular() {
		return nil, types.CreateError(types.InvalidInput, fmt.Sprintf("Attachment path %q is not a regular file.", path))
	}
	data, err := os.ReadFile(path)
	if err != nil {
		return nil, types.CreateError(types.InvalidInput, fmt.Sprintf("Attachment file %q cannot be read: %v", path, err))
	}
	return data, nil
}

// ValidateAttachmentFiles verifies every local attachment exists, is a regular file, and is readable.
func ValidateAttachmentFiles(paths []string) *types.McpError {
	for _, path := range paths {
		if _, err := readAttachmentFile(path); err != nil {
			return err
		}
	}
	return nil
}

func CreateDraft(options CreateDraftOptions) types.Result[map[string]any] {
	attachmentPayloads := make([]map[string]any, 0, len(options.Attachments))
	for _, filePath := range options.Attachments {
		data, attErr := readAttachmentFile(filePath)
		if attErr != nil {
			return types.Err[map[string]any](attErr)
		}
		attachmentPayloads = append(attachmentPayloads, map[string]any{
			"@odata.type":  "#microsoft.graph.fileAttachment",
			"name":         filepath.Base(filePath),
			"contentBytes": base64.StdEncoding.EncodeToString(data),
		})
	}
	contentType := "text"
	if options.HTML {
		contentType = "html"
	}
	prefix := mailboxPrefix(options.FromMailbox)
	payload := map[string]any{
		"subject": options.Subject,
		"body": map[string]any{
			"contentType": contentType,
			"content":     options.Body,
		},
		"toRecipients":  recipientsPayload(options.To),
		"ccRecipients":  recipientsPayload(options.Cc),
		"bccRecipients": recipientsPayload(options.Bcc),
	}
	if fromMailbox := strings.TrimSpace(options.FromMailbox); fromMailbox != "" {
		payload["from"] = map[string]any{"emailAddress": map[string]any{"address": fromMailbox}}
	}
	res := GraphRequest(prefix+"/messages", GraphRequestOptions{Method: "POST", Body: payload, HasBody: true})
	if !res.OK {
		return types.Err[map[string]any](res.Err)
	}
	resMap, _ := res.Value.(map[string]any)
	messageID := getString(resMap, "Id", "id")
	for _, attachmentPayload := range attachmentPayloads {
		uploadRes := GraphRequest(prefix+"/messages/"+encodeURIComponent(messageID)+"/attachments", GraphRequestOptions{
			Method:  "POST",
			Body:    attachmentPayload,
			HasBody: true,
		})
		if !uploadRes.OK {
			return types.Err[map[string]any](uploadRes.Err)
		}
	}
	return types.Ok(map[string]any{"entry_id": messageID})
}

func SendDraft(entryID string, fromMailbox ...string) types.Result[struct{}] {
	mailbox := ""
	if len(fromMailbox) > 0 {
		mailbox = fromMailbox[0]
	}
	prefix := mailboxPrefix(mailbox)
	res := GraphRequest(prefix+"/messages/"+encodeURIComponent(entryID)+"/send", GraphRequestOptions{Method: "POST"})
	if !res.OK {
		return types.Err[struct{}](res.Err)
	}
	return types.Ok(struct{}{})
}

func prependHTMLBody(existingHTML, replyHTML string) string {
	if existingHTML == "" {
		return replyHTML
	}
	loc := htmlBodyOpenPattern.FindStringIndex(existingHTML)
	if loc != nil {
		insertAt := loc[1]
		return existingHTML[:insertAt] + replyHTML + "<br><br>" + existingHTML[insertAt:]
	}
	return replyHTML + "<br><br>" + existingHTML
}

var htmlBodyOpenPattern = mustRegexp(`(?i)<body[^>]*>`)

type ReplyMailOptions struct {
	EntryID  string
	Body     string
	ReplyAll bool
	HTML     bool
	Send     bool
}

func ReplyMail(options ReplyMailOptions) types.Result[map[string]any] {
	action := "createReply"
	if options.ReplyAll {
		action = "createReplyAll"
	}
	var draftRes types.Result[any]
	if options.HTML {
		draftRes = GraphRequest("/me/messages/"+encodeURIComponent(options.EntryID)+"/"+action, GraphRequestOptions{Method: "POST"})
	} else {
		draftRes = GraphRequest("/me/messages/"+encodeURIComponent(options.EntryID)+"/"+action, GraphRequestOptions{
			Method:  "POST",
			Body:    map[string]any{"comment": options.Body},
			HasBody: true,
		})
	}
	if !draftRes.OK {
		return types.Err[map[string]any](draftRes.Err)
	}
	draftMap, _ := draftRes.Value.(map[string]any)
	replyDraftID := getString(draftMap, "Id", "id")
	if options.HTML {
		bodyObj := getMap(draftMap, "Body", "body")
		existingBody := ""
		if bodyObj != nil {
			if v, ok := bodyObj["Content"]; ok && v != nil {
				if s, ok := v.(string); ok {
					existingBody = s
				}
			} else if v, ok := bodyObj["content"]; ok && v != nil {
				if s, ok := v.(string); ok {
					existingBody = s
				}
			}
		}
		updateRes := GraphRequest("/me/messages/"+encodeURIComponent(replyDraftID), GraphRequestOptions{
			Method: "PATCH",
			Body: map[string]any{
				"body": map[string]any{
					"contentType": "html",
					"content":     prependHTMLBody(existingBody, options.Body),
				},
			},
			HasBody: true,
		})
		if !updateRes.OK {
			return types.Err[map[string]any](updateRes.Err)
		}
	}
	if options.Send {
		sendRes := SendDraft(replyDraftID)
		if !sendRes.OK {
			return types.Err[map[string]any](sendRes.Err)
		}
		return types.Ok(map[string]any{"entry_id": replyDraftID, "sent": true})
	}
	return types.Ok(map[string]any{"entry_id": replyDraftID, "sent": false})
}

func MoveMail(entryID, folder string) types.Result[struct{}] {
	res := GraphRequest("/me/messages/"+encodeURIComponent(entryID)+"/move", GraphRequestOptions{
		Method:  "POST",
		Body:    map[string]any{"destinationId": folder},
		HasBody: true,
	})
	if !res.OK {
		return types.Err[struct{}](res.Err)
	}
	return types.Ok(struct{}{})
}

func MarkRead(entryID string, unread bool) types.Result[struct{}] {
	res := GraphRequest("/me/messages/"+encodeURIComponent(entryID), GraphRequestOptions{
		Method:  "PATCH",
		Body:    map[string]any{"isRead": !unread},
		HasBody: true,
	})
	if !res.OK {
		return types.Err[struct{}](res.Err)
	}
	return types.Ok(struct{}{})
}

func FlagMail(entryID, flagStatus string) types.Result[struct{}] {
	if flagStatus == "" {
		flagStatus = "flagged"
	}
	if flagStatus != "flagged" && flagStatus != "complete" && flagStatus != "notFlagged" {
		return types.Err[struct{}](types.CreateError(types.InvalidInput, "flag_status must be one of: flagged, complete, notFlagged."))
	}
	res := GraphRequest("/me/messages/"+encodeURIComponent(entryID), GraphRequestOptions{
		Method:  "PATCH",
		Body:    map[string]any{"flag": map[string]any{"flagStatus": flagStatus}},
		HasBody: true,
	})
	if !res.OK {
		return types.Err[struct{}](res.Err)
	}
	return types.Ok(struct{}{})
}

// DeleteMail moves a message to Deleted Items, or permanently deletes it.
func DeleteMail(entryID string, permanent bool) types.Result[struct{}] {
	if !permanent {
		return MoveMail(entryID, "deleteditems")
	}
	res := GraphRequest("/me/messages/"+encodeURIComponent(entryID)+"/permanentDelete", GraphRequestOptions{Method: "POST"})
	if !res.OK {
		return types.Err[struct{}](res.Err)
	}
	return types.Ok(struct{}{})
}

type UpdateDraftOptions struct {
	EntryID     string
	FromMailbox string
	To          []string
	HasTo       bool
	Cc          []string
	HasCc       bool
	Bcc         []string
	HasBcc      bool
	Subject     *string
	Body        *string
	HTML        bool
}

// UpdateDraft patches only the supplied fields of an existing draft.
func UpdateDraft(options UpdateDraftOptions) types.Result[map[string]any] {
	payload := map[string]any{}
	if options.HasTo {
		payload["toRecipients"] = recipientsPayload(options.To)
	}
	if options.HasCc {
		payload["ccRecipients"] = recipientsPayload(options.Cc)
	}
	if options.HasBcc {
		payload["bccRecipients"] = recipientsPayload(options.Bcc)
	}
	if options.Subject != nil {
		payload["subject"] = *options.Subject
	}
	if options.Body != nil {
		contentType := "text"
		if options.HTML {
			contentType = "html"
		}
		payload["body"] = map[string]any{"contentType": contentType, "content": *options.Body}
	}
	if len(payload) == 0 {
		return types.Err[map[string]any](types.CreateError(types.InvalidInput, "update_draft requires at least one field to update."))
	}
	prefix := mailboxPrefix(options.FromMailbox)
	res := GraphRequest(prefix+"/messages/"+encodeURIComponent(options.EntryID), GraphRequestOptions{
		Method:  "PATCH",
		Body:    payload,
		HasBody: true,
	})
	if !res.OK {
		return types.Err[map[string]any](res.Err)
	}
	return types.Ok(map[string]any{"entry_id": options.EntryID})
}

func DeleteDraft(entryID, fromMailbox string) types.Result[struct{}] {
	prefix := mailboxPrefix(fromMailbox)
	res := GraphRequest(prefix+"/messages/"+encodeURIComponent(entryID), GraphRequestOptions{Method: "DELETE"})
	if !res.OK {
		return types.Err[struct{}](res.Err)
	}
	return types.Ok(struct{}{})
}

type ForwardMailOptions struct {
	EntryID string
	To      []string
	Body    string
	Send    bool
}

// ForwardMail creates a forward draft, sets its recipients, and optionally sends it.
func ForwardMail(options ForwardMailOptions) types.Result[map[string]any] {
	createOpts := GraphRequestOptions{Method: "POST"}
	if options.Body != "" {
		createOpts.Body = map[string]any{"comment": options.Body}
		createOpts.HasBody = true
	}
	res := GraphRequest("/me/messages/"+encodeURIComponent(options.EntryID)+"/createForward", createOpts)
	if !res.OK {
		return types.Err[map[string]any](res.Err)
	}
	draftMap, _ := res.Value.(map[string]any)
	draftID := getString(draftMap, "id", "Id")
	patchRes := GraphRequest("/me/messages/"+encodeURIComponent(draftID), GraphRequestOptions{
		Method:  "PATCH",
		Body:    map[string]any{"toRecipients": recipientsPayload(options.To)},
		HasBody: true,
	})
	if !patchRes.OK {
		return types.Err[map[string]any](patchRes.Err)
	}
	if options.Send {
		sendRes := SendDraft(draftID)
		if !sendRes.OK {
			return types.Err[map[string]any](sendRes.Err)
		}
	}
	return types.Ok(map[string]any{"entry_id": draftID, "sent": options.Send})
}
