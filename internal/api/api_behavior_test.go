package api

import (
	"bytes"
	"encoding/base64"
	"encoding/json"
	"io"
	"net/http"
	"strings"
	"testing"
	"time"

	"github.com/t128n/msoutlook-mcp/internal/auth"
)

func makeTestJWT(aud, scp string, expOffsetSec int) string {
	header, _ := json.Marshal(map[string]any{"alg": "none", "typ": "JWT"})
	payload, _ := json.Marshal(map[string]any{
		"aud": aud,
		"scp": scp,
		"exp": time.Now().Unix() + int64(expOffsetSec),
	})
	return base64.RawURLEncoding.EncodeToString(header) + "." + base64.RawURLEncoding.EncodeToString(payload) + ".sig"
}

type roundTripperFunc func(*http.Request) (*http.Response, error)

func (f roundTripperFunc) RoundTrip(req *http.Request) (*http.Response, error) { return f(req) }

func setupAPISession(t *testing.T, outlookToken, graphToken string) {
	t.Helper()
	t.Setenv("MSOUTLOOK_MCP_HOME", t.TempDir())
	auth.ClearTokenCache()
	local := make([]auth.LocalStorageItem, 0)
	if outlookToken != "" {
		local = append(local, auth.LocalStorageItem{
			Name:  "outlook",
			Value: `{"credentialType":"AccessToken","target":"https://outlook.office.com/Mail.ReadWrite","secret":"` + outlookToken + `"}`,
		})
	}
	if graphToken != "" {
		local = append(local, auth.LocalStorageItem{
			Name:  "graph",
			Value: `{"credentialType":"AccessToken","target":"https://graph.microsoft.com/Mail.ReadWrite","secret":"` + graphToken + `"}`,
		})
	}
	state := &auth.SessionState{
		Cookies: []auth.Cookie{},
		Origins: []auth.Origin{{Origin: "https://outlook.cloud.microsoft", LocalStorage: local}},
	}
	if err := auth.WriteSessionState(state); err != nil {
		t.Fatal(err)
	}
}

func TestListMailQueryMappingAndPagination(t *testing.T) {
	setupAPISession(t, makeTestJWT("https://outlook.office.com/", "Mail.ReadWrite", 3600), "")
	oldTransport := http.DefaultTransport
	var captured *http.Request
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		captured = req
		body := `{"value":[{"id":"m1","subject":"Hi","from":{"emailAddress":{"name":"Alice","address":"a@x.com"}},"toRecipients":[{"emailAddress":{"name":"Bob","address":"b@x.com"}}],"ccRecipients":[],"receivedDateTime":"2026-12-16T10:00:00Z","hasAttachments":true,"isRead":false,"importance":"High","conversationId":"c1","flag":{"flagStatus":"flagged"}},{"id":"m2"}]}`
		return &http.Response{StatusCode: 200, Header: http.Header{"Content-Type": []string{"application/json"}}, Body: io.NopCloser(bytes.NewBufferString(body)), Request: req}, nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })
	res := ListMail(ListMailOptions{Folder: "inbox", Limit: 1, UnreadOnly: true, SinceISO: "2026-12-01T00:00:00Z", Sort: "oldest"})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if captured == nil || !strings.HasPrefix(captured.URL.Path, "/api/v2.0/me/mailFolders/inbox/messages") {
		t.Fatalf("request=%v", captured)
	}
	query := captured.URL.RawQuery
	for _, expected := range []string{"%24top=2", "%24orderby=receivedDateTime+asc", "%24filter=isRead+eq+false+and+receivedDateTime+ge+2026-12-01T00%3A00%3A00Z", "flag"} {
		if !strings.Contains(query, expected) {
			t.Fatalf("query %q missing %q", query, expected)
		}
	}
	if res.Value["next_cursor"] != "1" {
		t.Fatalf("next_cursor=%v", res.Value["next_cursor"])
	}
	items := res.Value["items"].([]any)
	if len(items) != 1 {
		t.Fatalf("items=%v", items)
	}
	first := items[0].(map[string]any)
	if first["entry_id"] != "m1" || first["sender_name"] != "Alice" || first["sender_address"] != "a@x.com" || first["has_attachments"] != true || first["is_read"] != false || first["importance"] != "high" || first["conversation_id"] != "c1" || first["flag_status"] != "flagged" {
		t.Fatalf("first=%+v", first)
	}
	to := first["to"].([]string)
	if len(to) != 1 || to[0] != "b@x.com" {
		t.Fatalf("to=%v", to)
	}
}

func TestCreateDraftUsesExchangeRestPascalCase(t *testing.T) {
	setupAPISession(t, makeTestJWT("https://outlook.office.com/", "Mail.ReadWrite", 3600), "")
	oldTransport := http.DefaultTransport
	var capturedBody map[string]any
	var capturedPath string
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		capturedPath = req.URL.Path
		data, _ := io.ReadAll(req.Body)
		_ = json.Unmarshal(data, &capturedBody)
		body := `{"Id":"draft-1"}`
		return &http.Response{StatusCode: 200, Header: http.Header{"Content-Type": []string{"application/json"}}, Body: io.NopCloser(bytes.NewBufferString(body)), Request: req}, nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })
	res := CreateDraft(CreateDraftOptions{To: []string{"a@example.com"}, Cc: []string{}, Bcc: []string{}, Subject: "Test", Body: "Hello", HTML: false})
	if !res.OK || res.Value["entry_id"] != "draft-1" {
		t.Fatalf("res=%+v", res)
	}
	if capturedPath != "/api/v2.0/me/messages" {
		t.Fatalf("path=%s", capturedPath)
	}
	if capturedBody["Subject"] != "Test" || capturedBody["Body"].(map[string]any)["ContentType"] != "Text" {
		t.Fatalf("body=%+v", capturedBody)
	}
	to := capturedBody["ToRecipients"].([]any)
	if to[0].(map[string]any)["EmailAddress"].(map[string]any)["Address"] != "a@example.com" {
		t.Fatalf("to=%+v", to)
	}
}

func TestCreateDraftUsesGraphCamelCase(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	var capturedBody map[string]any
	var capturedURL string
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		capturedURL = req.URL.String()
		data, _ := io.ReadAll(req.Body)
		_ = json.Unmarshal(data, &capturedBody)
		body := `{"id":"draft-2"}`
		return &http.Response{StatusCode: 200, Header: http.Header{"Content-Type": []string{"application/json"}}, Body: io.NopCloser(bytes.NewBufferString(body)), Request: req}, nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })
	res := CreateDraft(CreateDraftOptions{To: []string{"a@example.com"}, Subject: "Test", Body: "Hello"})
	if !res.OK || res.Value["entry_id"] != "draft-2" {
		t.Fatalf("res=%+v", res)
	}
	if !strings.HasPrefix(capturedURL, "https://graph.microsoft.com/v1.0/me/messages") {
		t.Fatalf("url=%s", capturedURL)
	}
	if capturedBody["subject"] != "Test" || capturedBody["toRecipients"] == nil {
		t.Fatalf("body=%+v", capturedBody)
	}
}

func TestListRulesSchemaError(t *testing.T) {
	setupAPISession(t, makeTestJWT("https://outlook.office.com/", "Mail.ReadWrite", 3600), "")
	oldTransport := http.DefaultTransport
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		return &http.Response{StatusCode: 200, Header: http.Header{"Content-Type": []string{"application/json"}}, Body: io.NopCloser(bytes.NewBufferString(`{"notValue":[]}`)), Request: req}, nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })
	res := ListRules()
	if res.OK || res.Err.Code != "API_SCHEMA_CHANGED" || !strings.Contains(res.Err.Message, "GET /me/mailFolders/inbox/messageRules") {
		t.Fatalf("res=%+v", res)
	}
}
