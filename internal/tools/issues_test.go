package tools

import (
	"bytes"
	"encoding/base64"
	"encoding/json"
	"io"
	"net/http"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/t128n/msoutlook-mcp/internal/auth"
	"github.com/t128n/msoutlook-mcp/internal/config"
)

func issueToolsTestJWT(aud, scp string) string {
	encode := func(v any) string {
		data, _ := json.Marshal(v)
		return base64.RawURLEncoding.EncodeToString(data)
	}
	header := encode(map[string]any{"alg": "none", "typ": "JWT"})
	payload := encode(map[string]any{
		"aud": aud,
		"scp": scp,
		"exp": time.Now().Unix() + 3600,
	})
	return header + "." + payload + ".sig"
}

func issueSetupToolsAPISession(t *testing.T) {
	t.Helper()
	t.Setenv("MSOUTLOOK_MCP_HOME", t.TempDir())
	auth.ClearTokenCache()
	t.Cleanup(auth.ClearTokenCache)
	token := issueToolsTestJWT("https://graph.microsoft.com", "Mail.ReadWrite Calendars.ReadWrite")
	local := []auth.LocalStorageItem{{
		Name:  "graph",
		Value: `{"credentialType":"AccessToken","target":"https://graph.microsoft.com/Mail.ReadWrite","secret":"` + token + `"}`,
	}}
	state := &auth.SessionState{
		Cookies: []auth.Cookie{},
		Origins: []auth.Origin{{Origin: "https://outlook.cloud.microsoft", LocalStorage: local}},
	}
	if err := auth.WriteSessionState(state); err != nil {
		t.Fatal(err)
	}
}

type issueToolsRoundTripperFunc func(*http.Request) (*http.Response, error)

func (f issueToolsRoundTripperFunc) RoundTrip(req *http.Request) (*http.Response, error) {
	return f(req)
}

func issueWithToolsTransport(t *testing.T, fn issueToolsRoundTripperFunc) {
	t.Helper()
	oldTransport := http.DefaultTransport
	http.DefaultTransport = fn
	t.Cleanup(func() { http.DefaultTransport = oldTransport })
}

func issueToolsJSONResponse(req *http.Request, status int, body string) *http.Response {
	return &http.Response{
		StatusCode: status,
		Header:     http.Header{"Content-Type": []string{"application/json"}},
		Body:       io.NopCloser(bytes.NewBufferString(body)),
		Request:    req,
	}
}

func issueToolErrorCode(res ToolResponse) string {
	data, ok := res.Data.(map[string]any)
	if !ok {
		return ""
	}
	code, _ := data["error"].(string)
	return code
}

func issueSchemaProperty(t *testing.T, registry *ToolRegistry, toolName, prop string) map[string]any {
	t.Helper()
	for _, entry := range registry.List() {
		if entry.Name != toolName {
			continue
		}
		props, _ := entry.InputSchema["properties"].(map[string]any)
		p, _ := props[prop].(map[string]any)
		if p == nil {
			t.Fatalf("tool %s missing property %s", toolName, prop)
		}
		return p
	}
	t.Fatalf("tool %s not found", toolName)
	return nil
}

func TestToolSchemasEnumsAndMailboxDescriptions(t *testing.T) {
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))
	responseProp := issueSchemaProperty(t, registry, "respond_meeting", "response")
	responseEnum, ok := responseProp["enum"].([]string)
	if !ok || len(responseEnum) != 3 {
		t.Fatalf("response prop=%+v", responseProp)
	}
	flagProp := issueSchemaProperty(t, registry, "flag_mail", "flag_status")
	flagEnum, ok := flagProp["enum"].([]string)
	if !ok || len(flagEnum) != 3 {
		t.Fatalf("flag prop=%+v", flagProp)
	}
	for _, check := range [][2]string{
		{"list_folders", "mailbox"},
		{"list_mail", "mailbox"},
		{"create_draft", "from_mailbox"},
		{"send_draft", "from_mailbox"},
	} {
		prop := issueSchemaProperty(t, registry, check[0], check[1])
		desc, _ := prop["description"].(string)
		if !strings.Contains(desc, "SMTP") {
			t.Fatalf("%s.%s description=%q", check[0], check[1], desc)
		}
	}
}

func TestToolArgumentValidation(t *testing.T) {
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: true}))
	t.Setenv("MSOUTLOOK_MCP_HOME", t.TempDir())

	cases := []struct {
		name string
		args map[string]any
	}{
		{"respond_meeting", map[string]any{"entry_id": "ev1", "response": "maybe", "confirm": true}},
		{"flag_mail", map[string]any{"entry_id": "m1", "flag_status": "bogus", "confirm": true}},
		{"list_mail", map[string]any{"cursor": "not-a-page"}},
		{"list_mail", map[string]any{"cursor": "-1"}},
		{"search_mail", map[string]any{"query": "q", "cursor": "https://evil.example.com/page"}},
		{"search_mail", map[string]any{"query": "q", "cursor": "http://graph.microsoft.com/v1.0/me/messages"}},
		{"download_attachment", map[string]any{"entry_id": "m1", "dest_dir": t.TempDir()}},
		{"create_draft", map[string]any{"to": "a@example.com", "subject": "S", "body": "B", "attachments": []string{filepath.Join(t.TempDir(), "missing.txt")}}},
		{"create_draft", map[string]any{"to": "a@example.com", "subject": "S", "body": "B", "attachments": []string{t.TempDir()}}},
	}
	for _, tc := range cases {
		res := registry.Call(tc.name, tc.args)
		if !res.IsError || issueToolErrorCode(res) != "INVALID_ARGUMENT" {
			t.Fatalf("%s %v -> %+v", tc.name, tc.args, res)
		}
	}
}

func TestRespondMeetingGuardrailsAndResponses(t *testing.T) {
	issueSetupToolsAPISession(t)
	var capturedPath string
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		capturedPath = req.URL.Path
		return issueToolsJSONResponse(req, 200, `{}`), nil
	})

	disabled := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))
	res := disabled.Call("respond_meeting", map[string]any{"entry_id": "ev1", "response": "accept", "confirm": true})
	if !res.IsError || issueToolErrorCode(res) != "ALLOW_SEND_DISABLED" {
		t.Fatalf("res=%+v", res)
	}
	res = disabled.Call("respond_meeting", map[string]any{"entry_id": "ev1", "response": "accept", "send_response": false, "confirm": true})
	if res.IsError {
		t.Fatalf("send_response=false should not require allow_send: %+v", res)
	}
	if capturedPath != "/v1.0/me/events/ev1/accept" {
		t.Fatalf("path=%s", capturedPath)
	}

	enabled := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: true}))
	res = enabled.Call("respond_meeting", map[string]any{"entry_id": "ev2", "response": "tentative", "confirm": true})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	if capturedPath != "/v1.0/me/events/ev2/tentativelyAccept" {
		t.Fatalf("path=%s", capturedPath)
	}
}

func TestFlagMailToolValidationAndUpdate(t *testing.T) {
	issueSetupToolsAPISession(t)
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		return issueToolsJSONResponse(req, 200, `{}`), nil
	})
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))
	res := registry.Call("flag_mail", map[string]any{"entry_id": "m1", "flag_status": "flagged", "confirm": false})
	if !res.IsError || issueToolErrorCode(res) != "CONFIRM_REQUIRED" {
		t.Fatalf("res=%+v", res)
	}
	res = registry.Call("flag_mail", map[string]any{"entry_id": "m1", "flag_status": "notFlagged", "confirm": true})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data := res.Data.(map[string]any)
	if data["flag_status"] != "notFlagged" {
		t.Fatalf("data=%+v", data)
	}
}

func TestListFoldersToolReturnsTreeAndHonorsMailbox(t *testing.T) {
	issueSetupToolsAPISession(t)
	var rawURLs []string
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		rawURLs = append(rawURLs, req.URL.String())
		switch req.URL.Path {
		case "/v1.0/users/shared@contoso.com/mailFolders":
			return issueToolsJSONResponse(req, 200, `{"value":[{"id":"f1","displayName":"Inbox","unreadItemCount":1,"totalItemCount":4}]}`), nil
		case "/v1.0/users/shared@contoso.com/mailFolders/f1/childFolders":
			return issueToolsJSONResponse(req, 200, `{"value":[{"id":"f2","displayName":"Child","parentFolderId":"f1"}]}`), nil
		default:
			t.Fatalf("unexpected path %s", req.URL.Path)
			return nil, nil
		}
	})
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))
	res := registry.Call("list_folders", map[string]any{"max_depth": 2, "mailbox": "shared@contoso.com"})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data := res.Data.(map[string]any)
	folders := data["folders"].([]any)
	if len(folders) != 1 {
		t.Fatalf("data=%+v", data)
	}
	root := folders[0].(map[string]any)
	children := root["children"].([]any)
	if len(children) != 1 || children[0].(map[string]any)["id"] != "f2" {
		t.Fatalf("root=%+v", root)
	}
	if len(rawURLs) != 2 || !strings.Contains(rawURLs[0], "shared%40contoso.com") {
		t.Fatalf("rawURLs=%v", rawURLs)
	}
}

func TestListMailToolPaginationAndCursorValidation(t *testing.T) {
	issueSetupToolsAPISession(t)
	body := `{"value":[{"id":"m1","flag":{"flagStatus":"complete"}},{"id":"m2"}]}`
	var captured *http.Request
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		captured = req
		return issueToolsJSONResponse(req, 200, body), nil
	})
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))
	res := registry.Call("list_mail", map[string]any{"limit": 1})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data := res.Data.(map[string]any)
	if data["count"] != 1 || data["truncated"] != true || data["next_cursor"] != "1" {
		t.Fatalf("data=%+v", data)
	}
	items := data["items"].([]any)
	if len(items) != 1 || items[0].(map[string]any)["flag_status"] != "complete" {
		t.Fatalf("items=%+v", items)
	}
	if !strings.Contains(captured.URL.RawQuery, "%24top=2") {
		t.Fatalf("query=%s", captured.URL.RawQuery)
	}

	body = `{"value":[{"id":"m1"}]}`
	res = registry.Call("list_mail", map[string]any{"limit": 1})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data = res.Data.(map[string]any)
	if data["truncated"] != false {
		t.Fatalf("data=%+v", data)
	}
	if _, exists := data["next_cursor"]; exists {
		t.Fatalf("next_cursor should be omitted: %+v", data)
	}
}

func TestSearchMailToolFolderCursorAndTruncation(t *testing.T) {
	issueSetupToolsAPISession(t)
	nextLink := "https://graph.microsoft.com/v1.0/me/mailFolders/Archive/messages?$skiptoken=page2"
	body := `{"value":[{"id":"m1"}],"@odata.nextLink":"` + nextLink + `"}`
	var captured *http.Request
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		captured = req
		return issueToolsJSONResponse(req, 200, body), nil
	})
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))
	res := registry.Call("search_mail", map[string]any{"query": "hello", "folder": "Archive", "limit": 2})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data := res.Data.(map[string]any)
	if data["truncated"] != true || data["next_cursor"] != nextLink {
		t.Fatalf("data=%+v", data)
	}
	if captured.URL.Path != "/v1.0/me/mailFolders/Archive/messages" {
		t.Fatalf("path=%s", captured.URL.Path)
	}

	body = `{"value":[{"id":"m2"}]}`
	res = registry.Call("search_mail", map[string]any{"query": "hello", "cursor": nextLink})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data = res.Data.(map[string]any)
	if data["truncated"] != false {
		t.Fatalf("data=%+v", data)
	}
	if _, exists := data["next_cursor"]; exists {
		t.Fatalf("next_cursor should be omitted: %+v", data)
	}
	if captured.URL.String() != nextLink {
		t.Fatalf("cursor request url=%s", captured.URL.String())
	}
}

func TestListEventsToolCalendarSelection(t *testing.T) {
	issueSetupToolsAPISession(t)
	var viewPath string
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		if req.URL.Path == "/v1.0/me/calendars" {
			return issueToolsJSONResponse(req, 200, `{"value":[{"id":"cal-1","name":"Work","isDefault":true}]}`), nil
		}
		viewPath = req.URL.Path
		return issueToolsJSONResponse(req, 200, `{"value":[{"id":"e1","subject":"Standup"}]}`), nil
	})
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))
	res := registry.Call("list_events", map[string]any{"calendar": "work"})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	if viewPath != "/v1.0/me/calendars/cal-1/calendarView" {
		t.Fatalf("viewPath=%s", viewPath)
	}
	data := res.Data.(map[string]any)
	if data["count"] != 1 {
		t.Fatalf("data=%+v", data)
	}

	res = registry.Call("list_events", map[string]any{"calendar": "Missing"})
	if !res.IsError || issueToolErrorCode(res) != "NOT_FOUND" {
		t.Fatalf("res=%+v", res)
	}
}

func TestFindFreeslotsToolsSurfaceAPIErrors(t *testing.T) {
	issueSetupToolsAPISession(t)
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		return issueToolsJSONResponse(req, 403, `{"error":{"message":"Forbidden"}}`), nil
	})
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))
	res := registry.Call("find_freeslots", map[string]any{"duration_minutes": 30, "days_ahead": 7, "limit": 10})
	if !res.IsError || issueToolErrorCode(res) == "" {
		t.Fatalf("res=%+v", res)
	}
	res = registry.Call("find_freeslots_multi", map[string]any{"attendees": "a@example.com,b@example.com"})
	if !res.IsError || issueToolErrorCode(res) == "" {
		t.Fatalf("res=%+v", res)
	}
}

func TestDownloadAttachmentToolIndexAndFilenameSafety(t *testing.T) {
	issueSetupToolsAPISession(t)
	name := "../evil.txt"
	requests := 0
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		requests++
		encodedName, _ := json.Marshal(name)
		return issueToolsJSONResponse(req, 200, `{"value":[{"name":`+string(encodedName)+`,"contentBytes":"aGk=","size":2}]}`), nil
	})
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))
	destDir := t.TempDir()
	res := registry.Call("download_attachment", map[string]any{"entry_id": "m1", "dest_dir": destDir})
	if !res.IsError || issueToolErrorCode(res) != "INVALID_ARGUMENT" || requests != 0 {
		t.Fatalf("missing index res=%+v requests=%d", res, requests)
	}
	res = registry.Call("download_attachment", map[string]any{"entry_id": "m1", "index": 0, "dest_dir": destDir})
	if !res.IsError || issueToolErrorCode(res) != "INVALID_INPUT" {
		t.Fatalf("unsafe name res=%+v", res)
	}
	entries, _ := os.ReadDir(destDir)
	if len(entries) != 0 {
		t.Fatalf("unsafe name wrote files: %v", entries)
	}

	name = ""
	res = registry.Call("download_attachment", map[string]any{"entry_id": "m1", "index": 0, "dest_dir": destDir})
	if res.IsError {
		t.Fatalf("fallback res=%+v", res)
	}
	data := res.Data.(map[string]any)
	if data["name"] != "attachment_0" {
		t.Fatalf("data=%+v", data)
	}
	if _, err := os.Stat(filepath.Join(destDir, "attachment_0")); err != nil {
		t.Fatal(err)
	}
}

func TestCreateDraftAndSendDraftToolsFromMailboxAndAttachmentErrors(t *testing.T) {
	issueSetupToolsAPISession(t)
	attachmentFile := filepath.Join(t.TempDir(), "note.txt")
	if err := os.WriteFile(attachmentFile, []byte("hello"), 0o644); err != nil {
		t.Fatal(err)
	}
	var paths []string
	var draftBody map[string]any
	uploadStatus := 200
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		paths = append(paths, req.URL.Path)
		if req.URL.Path == "/v1.0/users/shared@contoso.com/messages" {
			data, _ := io.ReadAll(req.Body)
			_ = json.Unmarshal(data, &draftBody)
			return issueToolsJSONResponse(req, 200, `{"id":"d1"}`), nil
		}
		if strings.HasSuffix(req.URL.Path, "/attachments") {
			return issueToolsJSONResponse(req, uploadStatus, `{"id":"att1"}`), nil
		}
		return issueToolsJSONResponse(req, 200, `{}`), nil
	})
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: true}))
	res := registry.Call("create_draft", map[string]any{
		"to":           "a@example.com",
		"subject":      "S",
		"body":         "B",
		"from_mailbox": "shared@contoso.com",
		"attachments":  []string{attachmentFile},
	})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	if len(paths) != 2 || paths[0] != "/v1.0/users/shared@contoso.com/messages" || paths[1] != "/v1.0/users/shared@contoso.com/messages/d1/attachments" {
		t.Fatalf("paths=%v", paths)
	}
	from := draftBody["from"].(map[string]any)["emailAddress"].(map[string]any)
	if from["address"] != "shared@contoso.com" {
		t.Fatalf("body=%+v", draftBody)
	}

	uploadStatus = 400
	res = registry.Call("create_draft", map[string]any{
		"to":           "a@example.com",
		"subject":      "S",
		"body":         "B",
		"from_mailbox": "shared@contoso.com",
		"attachments":  []string{attachmentFile},
	})
	if !res.IsError || issueToolErrorCode(res) == "" {
		t.Fatalf("upload failure res=%+v", res)
	}

	paths = nil
	res = registry.Call("send_draft", map[string]any{"entry_id": "d1", "from_mailbox": "shared@contoso.com", "confirm": true})
	if res.IsError {
		t.Fatalf("send res=%+v", res)
	}
	if len(paths) != 1 || paths[0] != "/v1.0/users/shared@contoso.com/messages/d1/send" {
		t.Fatalf("paths=%v", paths)
	}
}

func newIssuesRegistryWithPaths(guardrails *config.Guardrails, paths config.AppPaths) *ToolRegistry {
	return CreateTools(ToolContext{
		Guardrails: guardrails,
		Paths:      paths,
		Version:    "0.3.1",
		Now:        time.Now,
	})
}

func TestDeleteMailToolConfirmAndDeleteSemantics(t *testing.T) {
	issueSetupToolsAPISession(t)
	type call struct {
		method string
		path   string
		body   map[string]any
	}
	var calls []call
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		c := call{method: req.Method, path: req.URL.Path}
		if req.Body != nil {
			data, _ := io.ReadAll(req.Body)
			_ = json.Unmarshal(data, &c.body)
		}
		calls = append(calls, c)
		return issueToolsJSONResponse(req, 200, `{}`), nil
	})
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))

	res := registry.Call("delete_mail", map[string]any{"entry_id": "m1"})
	if !res.IsError || issueToolErrorCode(res) != "CONFIRM_REQUIRED" {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 0 {
		t.Fatalf("calls=%+v", calls)
	}

	res = registry.Call("delete_mail", map[string]any{"entry_id": "m1", "confirm": true})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data := res.Data.(map[string]any)
	if data["ok"] != true || data["entry_id"] != "m1" || data["permanent"] != false {
		t.Fatalf("data=%+v", data)
	}
	if len(calls) != 1 || calls[0].method != "POST" || calls[0].path != "/v1.0/me/messages/m1/move" || calls[0].body["destinationId"] != "deleteditems" {
		t.Fatalf("calls=%+v", calls)
	}

	res = registry.Call("delete_mail", map[string]any{"entry_id": "m2", "permanent": true, "confirm": true})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data = res.Data.(map[string]any)
	if data["permanent"] != true {
		t.Fatalf("data=%+v", data)
	}
	if len(calls) != 2 || calls[1].method != "POST" || calls[1].path != "/v1.0/me/messages/m2/permanentDelete" {
		t.Fatalf("calls=%+v", calls)
	}
}

func TestUpdateDraftToolValidationAndFields(t *testing.T) {
	issueSetupToolsAPISession(t)
	type call struct {
		method string
		path   string
		body   map[string]any
	}
	var calls []call
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		c := call{method: req.Method, path: req.URL.Path}
		if req.Body != nil {
			data, _ := io.ReadAll(req.Body)
			_ = json.Unmarshal(data, &c.body)
		}
		calls = append(calls, c)
		return issueToolsJSONResponse(req, 200, `{}`), nil
	})
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))

	res := registry.Call("update_draft", map[string]any{"entry_id": "d1", "confirm": true})
	if !res.IsError || issueToolErrorCode(res) != "INVALID_ARGUMENT" {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 0 {
		t.Fatalf("calls=%+v", calls)
	}

	res = registry.Call("update_draft", map[string]any{"entry_id": "d1", "subject": "Hi"})
	if !res.IsError || issueToolErrorCode(res) != "CONFIRM_REQUIRED" {
		t.Fatalf("res=%+v", res)
	}

	res = registry.Call("update_draft", map[string]any{
		"entry_id": "d1",
		"to":       "a@example.com; b@example.com",
		"subject":  "Hi",
		"confirm":  true,
	})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data := res.Data.(map[string]any)
	if data["ok"] != true || data["entry_id"] != "d1" || data["updated"] != true {
		t.Fatalf("data=%+v", data)
	}
	if len(calls) != 1 || calls[0].method != "PATCH" || calls[0].path != "/v1.0/me/messages/d1" {
		t.Fatalf("calls=%+v", calls)
	}
	if calls[0].body["subject"] != "Hi" {
		t.Fatalf("body=%+v", calls[0].body)
	}
	if _, exists := calls[0].body["body"]; exists {
		t.Fatalf("body should be omitted: %+v", calls[0].body)
	}
	to := calls[0].body["toRecipients"].([]any)
	if len(to) != 2 {
		t.Fatalf("to=%+v", to)
	}

	res = registry.Call("update_draft", map[string]any{
		"entry_id":     "d2",
		"from_mailbox": "shared@contoso.com",
		"body":         "Updated body",
		"html":         true,
		"confirm":      true,
	})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 2 || calls[1].path != "/v1.0/users/shared@contoso.com/messages/d2" {
		t.Fatalf("calls=%+v", calls)
	}
	bodyPayload := calls[1].body["body"].(map[string]any)
	if bodyPayload["contentType"] != "html" || bodyPayload["content"] != "Updated body" {
		t.Fatalf("body=%+v", bodyPayload)
	}
	if _, exists := calls[1].body["subject"]; exists {
		t.Fatalf("subject should be omitted: %+v", calls[1].body)
	}
}

func TestDeleteDraftToolConfirmAndMailbox(t *testing.T) {
	issueSetupToolsAPISession(t)
	var calls []string
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		calls = append(calls, req.Method+" "+req.URL.Path)
		return issueToolsJSONResponse(req, 200, `{}`), nil
	})
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))

	res := registry.Call("delete_draft", map[string]any{"entry_id": "d1"})
	if !res.IsError || issueToolErrorCode(res) != "CONFIRM_REQUIRED" {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 0 {
		t.Fatalf("calls=%v", calls)
	}

	res = registry.Call("delete_draft", map[string]any{"entry_id": "d1", "from_mailbox": "shared@contoso.com", "confirm": true})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data := res.Data.(map[string]any)
	if data["ok"] != true || data["entry_id"] != "d1" || data["deleted"] != true {
		t.Fatalf("data=%+v", data)
	}
	if len(calls) != 1 || calls[0] != "DELETE /v1.0/users/shared@contoso.com/messages/d1" {
		t.Fatalf("calls=%v", calls)
	}
}

func TestForwardMailToolGatingAndSend(t *testing.T) {
	issueSetupToolsAPISession(t)
	type call struct {
		method string
		path   string
		body   map[string]any
	}
	var calls []call
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		c := call{method: req.Method, path: req.URL.Path}
		if req.Body != nil {
			data, _ := io.ReadAll(req.Body)
			_ = json.Unmarshal(data, &c.body)
		}
		calls = append(calls, c)
		if strings.HasSuffix(req.URL.Path, "/createForward") {
			return issueToolsJSONResponse(req, 201, `{"id":"f1"}`), nil
		}
		return issueToolsJSONResponse(req, 200, `{}`), nil
	})

	disabled := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))
	res := disabled.Call("forward_mail", map[string]any{"entry_id": "m1", "to": "a@example.com", "send": true})
	if !res.IsError || issueToolErrorCode(res) != "CONFIRM_REQUIRED" {
		t.Fatalf("res=%+v", res)
	}
	res = disabled.Call("forward_mail", map[string]any{"entry_id": "m1", "to": "a@example.com", "send": true, "confirm": true})
	if !res.IsError || issueToolErrorCode(res) != "ALLOW_SEND_DISABLED" {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 0 {
		t.Fatalf("calls=%+v", calls)
	}

	res = disabled.Call("forward_mail", map[string]any{"entry_id": "m1", "to": "a@example.com;b@example.com"})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data := res.Data.(map[string]any)
	if data["ok"] != true || data["entry_id"] != "f1" || data["sent"] != false {
		t.Fatalf("data=%+v", data)
	}
	if len(calls) != 2 || calls[0].path != "/v1.0/me/messages/m1/createForward" || calls[1].path != "/v1.0/me/messages/f1" {
		t.Fatalf("calls=%+v", calls)
	}
	to := calls[1].body["toRecipients"].([]any)
	if len(to) != 2 {
		t.Fatalf("to=%+v", to)
	}

	calls = nil
	enabled := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: true}))
	res = enabled.Call("forward_mail", map[string]any{"entry_id": "m1", "to": "a@example.com", "body": "FYI", "send": true, "confirm": true})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data = res.Data.(map[string]any)
	if data["sent"] != true {
		t.Fatalf("data=%+v", data)
	}
	if len(calls) != 3 || calls[0].body["comment"] != "FYI" || calls[2].method != "POST" || calls[2].path != "/v1.0/me/messages/f1/send" {
		t.Fatalf("calls=%+v", calls)
	}
}

func TestUpdateEventToolValidationAndPayload(t *testing.T) {
	issueSetupToolsAPISession(t)
	type call struct {
		method string
		path   string
		body   map[string]any
	}
	var calls []call
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		c := call{method: req.Method, path: req.URL.Path}
		if req.Body != nil {
			data, _ := io.ReadAll(req.Body)
			_ = json.Unmarshal(data, &c.body)
		}
		calls = append(calls, c)
		return issueToolsJSONResponse(req, 200, `{}`), nil
	})
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: true}))

	res := registry.Call("update_event", map[string]any{"entry_id": "e1", "confirm": true})
	if !res.IsError || issueToolErrorCode(res) != "INVALID_ARGUMENT" {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 0 {
		t.Fatalf("calls=%+v", calls)
	}

	res = registry.Call("update_event", map[string]any{"entry_id": "e1", "subject": "Updated"})
	if !res.IsError || issueToolErrorCode(res) != "CONFIRM_REQUIRED" {
		t.Fatalf("res=%+v", res)
	}
	disabled := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))
	res = disabled.Call("update_event", map[string]any{"entry_id": "e1", "subject": "Updated", "confirm": true})
	if !res.IsError || issueToolErrorCode(res) != "ALLOW_SEND_DISABLED" {
		t.Fatalf("disabled res=%+v", res)
	}

	res = registry.Call("update_event", map[string]any{
		"entry_id":  "e1",
		"subject":   "Updated",
		"end":       "2026-12-17T10:00:00Z",
		"location":  "Room 2",
		"attendees": "a@example.com,b@example.com",
		"confirm":   true,
	})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data := res.Data.(map[string]any)
	if data["ok"] != true || data["entry_id"] != "e1" || data["updated"] != true {
		t.Fatalf("data=%+v", data)
	}
	if len(calls) != 1 || calls[0].method != "PATCH" || calls[0].path != "/v1.0/me/events/e1" {
		t.Fatalf("calls=%+v", calls)
	}
	body := calls[0].body
	if body["subject"] != "Updated" {
		t.Fatalf("body=%+v", body)
	}
	if _, exists := body["start"]; exists {
		t.Fatalf("start should be omitted: %+v", body)
	}
	end := body["end"].(map[string]any)
	if end["dateTime"] != "2026-12-17T10:00:00Z" || end["timeZone"] != "UTC" {
		t.Fatalf("end=%+v", end)
	}
	loc := body["location"].(map[string]any)
	if loc["displayName"] != "Room 2" {
		t.Fatalf("location=%+v", loc)
	}
	attendees := body["attendees"].([]any)
	if len(attendees) != 2 || attendees[0].(map[string]any)["type"] != "required" {
		t.Fatalf("attendees=%+v", attendees)
	}
}

func TestDeleteAndCancelEventTools(t *testing.T) {
	issueSetupToolsAPISession(t)
	type call struct {
		method string
		path   string
		body   map[string]any
	}
	var calls []call
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		c := call{method: req.Method, path: req.URL.Path}
		if req.Body != nil {
			data, _ := io.ReadAll(req.Body)
			_ = json.Unmarshal(data, &c.body)
		}
		calls = append(calls, c)
		return issueToolsJSONResponse(req, 200, `{}`), nil
	})

	disabled := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))
	res := disabled.Call("delete_event", map[string]any{"entry_id": "e1"})
	if !res.IsError || issueToolErrorCode(res) != "CONFIRM_REQUIRED" {
		t.Fatalf("res=%+v", res)
	}
	res = disabled.Call("delete_event", map[string]any{"entry_id": "e1", "confirm": true})
	if !res.IsError || issueToolErrorCode(res) != "ALLOW_SEND_DISABLED" {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 0 {
		t.Fatalf("calls=%+v", calls)
	}

	res = disabled.Call("cancel_event", map[string]any{"entry_id": "e2", "comment": "No"})
	if !res.IsError || issueToolErrorCode(res) != "CONFIRM_REQUIRED" {
		t.Fatalf("res=%+v", res)
	}
	res = disabled.Call("cancel_event", map[string]any{"entry_id": "e2", "comment": "No", "confirm": true})
	if !res.IsError || issueToolErrorCode(res) != "ALLOW_SEND_DISABLED" {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 0 {
		t.Fatalf("calls=%+v", calls)
	}

	enabled := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: true}))
	res = enabled.Call("delete_event", map[string]any{"entry_id": "e1", "confirm": true})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data := res.Data.(map[string]any)
	if data["ok"] != true || data["entry_id"] != "e1" || data["deleted"] != true {
		t.Fatalf("data=%+v", data)
	}
	if len(calls) != 1 || calls[0].method != "DELETE" || calls[0].path != "/v1.0/me/events/e1" {
		t.Fatalf("calls=%+v", calls)
	}

	res = enabled.Call("cancel_event", map[string]any{"entry_id": "e2", "comment": "No", "confirm": true})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data = res.Data.(map[string]any)
	if data["ok"] != true || data["entry_id"] != "e2" || data["cancelled"] != true {
		t.Fatalf("data=%+v", data)
	}
	if len(calls) != 2 || calls[1].method != "POST" || calls[1].path != "/v1.0/me/events/e2/cancel" || calls[1].body["comment"] != "No" {
		t.Fatalf("calls=%+v", calls)
	}

	res = enabled.Call("cancel_event", map[string]any{"entry_id": "e3", "confirm": true})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 3 || len(calls[2].body) != 0 {
		t.Fatalf("calls=%+v", calls)
	}
}

func TestListCalendarsTool(t *testing.T) {
	issueSetupToolsAPISession(t)
	var captured *http.Request
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		captured = req
		return issueToolsJSONResponse(req, 200, `{"value":[{"id":"cal-1","name":"Work","isDefault":true},{"id":"cal-2","name":"Family","isDefault":false}]}`), nil
	})
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))
	res := registry.Call("list_calendars", map[string]any{})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data := res.Data.(map[string]any)
	if data["count"] != 2 {
		t.Fatalf("data=%+v", data)
	}
	calendars := data["calendars"].([]any)
	first := calendars[0].(map[string]any)
	if first["id"] != "cal-1" || first["name"] != "Work" || first["is_default"] != true {
		t.Fatalf("first=%+v", first)
	}
	if captured.URL.Path != "/v1.0/me/calendars" || !strings.Contains(captured.URL.RawQuery, "isDefault") {
		t.Fatalf("captured=%s", captured.URL.String())
	}
}

func TestReadMailToolFlagReadback(t *testing.T) {
	issueSetupToolsAPISession(t)
	issueWithToolsTransport(t, func(req *http.Request) (*http.Response, error) {
		return issueToolsJSONResponse(req, 200, `{"id":"m1","subject":"Flagged","flag":{"flagStatus":"complete"},"body":{"contentType":"text","content":"Hi"},"attachments":[]}`), nil
	})
	registry := newTestRegistry(config.NewGuardrails(config.Config{Version: 1, AllowSend: false}))
	res := registry.Call("read_mail", map[string]any{"entry_id": "m1"})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data := res.Data.(map[string]any)
	if data["flag_status"] != "complete" {
		t.Fatalf("data=%+v", data)
	}
}

func TestSetAllowSendPersistsAndUpdatesGuardrails(t *testing.T) {
	t.Setenv("MSOUTLOOK_MCP_HOME", t.TempDir())
	paths := config.DefaultPaths()
	guardrails := config.GuardrailsFromPaths(paths)
	registry := newIssuesRegistryWithPaths(guardrails, paths)

	res := registry.Call("set_allow_send", map[string]any{"confirm": true})
	if !res.IsError || issueToolErrorCode(res) != "INVALID_ARGUMENT" {
		t.Fatalf("missing enabled res=%+v", res)
	}
	if config.HasConfig(paths) {
		t.Fatal("config should not be created on invalid arguments")
	}

	res = registry.Call("set_allow_send", map[string]any{"enabled": true})
	if !res.IsError || issueToolErrorCode(res) != "CONFIRM_REQUIRED" {
		t.Fatalf("unconfirmed res=%+v", res)
	}
	if config.HasConfig(paths) {
		t.Fatal("config should not be written before confirm")
	}

	res = registry.Call("set_allow_send", map[string]any{"enabled": true, "confirm": true})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data := res.Data.(map[string]any)
	if data["ok"] != true || data["allow_send_direct"] != true || data["policy"] == "" {
		t.Fatalf("data=%+v", data)
	}
	cfg, err := config.LoadConfig(paths)
	if err != nil || !cfg.AllowSend {
		t.Fatalf("cfg=%+v err=%v", cfg, err)
	}
	status := registry.Call("guardrails_status", map[string]any{})
	if status.IsError || status.Data.(map[string]any)["allow_send_direct"] != true {
		t.Fatalf("status=%+v", status)
	}

	res = registry.Call("set_allow_send", map[string]any{"enabled": false, "confirm": true})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	data = res.Data.(map[string]any)
	if data["allow_send_direct"] != false {
		t.Fatalf("data=%+v", data)
	}
	cfg, err = config.LoadConfig(paths)
	if err != nil || cfg.AllowSend {
		t.Fatalf("cfg=%+v err=%v", cfg, err)
	}
	status = registry.Call("guardrails_status", map[string]any{})
	if status.IsError || status.Data.(map[string]any)["allow_send_direct"] != false {
		t.Fatalf("status=%+v", status)
	}
}

func TestSetAllowSendUpdatesInMemoryGuardrailsAndReportsConfigErrors(t *testing.T) {
	t.Setenv("MSOUTLOOK_MCP_HOME", t.TempDir())
	paths := config.DefaultPaths()
	guardrails := config.NewGuardrails(config.Config{Version: 1, AllowSend: false})
	registry := newIssuesRegistryWithPaths(guardrails, paths)

	res := registry.Call("set_allow_send", map[string]any{"enabled": true, "confirm": true})
	if res.IsError {
		t.Fatalf("res=%+v", res)
	}
	status := registry.Call("guardrails_status", map[string]any{})
	if status.IsError || status.Data.(map[string]any)["allow_send_direct"] != true {
		t.Fatalf("status=%+v", status)
	}

	badPaths := config.DefaultPaths()
	if err := os.MkdirAll(badPaths.ConfigDir, 0o700); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(badPaths.ConfigFile, []byte(`{"version":2,"allow_send":false}`), 0o600); err != nil {
		t.Fatal(err)
	}
	badRegistry := newIssuesRegistryWithPaths(guardrails, badPaths)
	res = badRegistry.Call("set_allow_send", map[string]any{"enabled": true, "confirm": true})
	if !res.IsError || issueToolErrorCode(res) != "CONFIG_ERROR" {
		t.Fatalf("res=%+v", res)
	}
	data := res.Data.(map[string]any)
	hint, _ := data["hint"].(string)
	if hint == "" {
		t.Fatalf("expected config hint in error: %+v", data)
	}
	if msg, _ := data["message"].(string); !strings.Contains(msg, "version") {
		t.Fatalf("message=%q", msg)
	}
}
