package api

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
)

func apiIssueJSONResponse(req *http.Request, status int, body string) *http.Response {
	return &http.Response{
		StatusCode: status,
		Header:     http.Header{"Content-Type": []string{"application/json"}},
		Body:       io.NopCloser(bytes.NewBufferString(body)),
		Request:    req,
	}
}

func TestListFoldersDepthAndMailbox(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	var paths []string
	var rawURLs []string
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		paths = append(paths, req.URL.Path)
		rawURLs = append(rawURLs, req.URL.String())
		switch req.URL.Path {
		case "/v1.0/users/shared@contoso.com/mailFolders":
			return apiIssueJSONResponse(req, 200, `{"value":[{"id":"f1","displayName":"Inbox","unreadItemCount":2,"totalItemCount":10}]}`), nil
		case "/v1.0/users/shared@contoso.com/mailFolders/f1/childFolders":
			return apiIssueJSONResponse(req, 200, `{"value":[{"id":"f2","displayName":"Sub","unreadItemCount":1,"totalItemCount":3,"parentFolderId":"f1"}]}`), nil
		default:
			t.Fatalf("unexpected request path %s", req.URL.Path)
			return nil, nil
		}
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })
	res := ListFolders(ListFoldersOptions{MaxDepth: 2, Mailbox: "shared@contoso.com"})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if len(rawURLs) != 2 {
		t.Fatalf("urls=%v", rawURLs)
	}
	if !strings.Contains(rawURLs[0], "shared%40contoso.com") {
		t.Fatalf("mailbox was not URL-encoded: %s", rawURLs[0])
	}
	for _, p := range paths {
		if strings.Contains(p, "f2/childFolders") {
			t.Fatalf("fetched beyond max depth: %v", paths)
		}
	}
	if len(res.Value) != 1 {
		t.Fatalf("folders=%+v", res.Value)
	}
	root := res.Value[0].(map[string]any)
	if root["id"] != "f1" || root["name"] != "Inbox" || root["parent_id"] != "" {
		t.Fatalf("root=%+v", root)
	}
	if root["unread_count"] != float64(2) || root["total_count"] != float64(10) {
		t.Fatalf("root=%+v", root)
	}
	children := root["children"].([]any)
	if len(children) != 1 {
		t.Fatalf("children=%+v", children)
	}
	child := children[0].(map[string]any)
	if child["id"] != "f2" || child["parent_id"] != "f1" {
		t.Fatalf("child=%+v", child)
	}
	if grandchildren, ok := child["children"].([]any); !ok || len(grandchildren) != 0 {
		t.Fatalf("child children=%+v", child["children"])
	}
}

func TestListFoldersDepthOneSkipsChildren(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	var paths []string
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		paths = append(paths, req.URL.Path)
		return apiIssueJSONResponse(req, 200, `{"value":[{"id":"f1","displayName":"Inbox","unreadItemCount":0,"totalItemCount":0}]}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })
	res := ListFolders(ListFoldersOptions{MaxDepth: 1})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if len(paths) != 1 || paths[0] != "/v1.0/me/mailFolders" {
		t.Fatalf("paths=%v", paths)
	}
	root := res.Value[0].(map[string]any)
	if children := root["children"].([]any); len(children) != 0 {
		t.Fatalf("children=%+v", children)
	}
}

func TestListMailMailboxCursorFlagAndConditionalNextCursor(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	var captured *http.Request
	responseBody := `{"value":[{"id":"m1","subject":"One","flag":{"flagStatus":"complete"}},{"id":"m2","subject":"Two"}]}`
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		captured = req
		return apiIssueJSONResponse(req, 200, responseBody), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	res := ListMail(ListMailOptions{Folder: "inbox", Limit: 1, Cursor: "5", Mailbox: "shared@x.com"})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if captured.URL.Path != "/v1.0/users/shared@x.com/mailFolders/inbox/messages" {
		t.Fatalf("path=%s", captured.URL.Path)
	}
	query := captured.URL.RawQuery
	for _, expected := range []string{"%24top=2", "%24skip=5", "flag"} {
		if !strings.Contains(query, expected) {
			t.Fatalf("query %q missing %q", query, expected)
		}
	}
	if res.Value["next_cursor"] != "6" {
		t.Fatalf("next_cursor=%v", res.Value["next_cursor"])
	}
	items := res.Value["items"].([]any)
	if len(items) != 1 {
		t.Fatalf("items=%+v", items)
	}
	if items[0].(map[string]any)["flag_status"] != "complete" {
		t.Fatalf("item=%+v", items[0])
	}

	responseBody = `{"value":[{"id":"m1"}]}`
	res = ListMail(ListMailOptions{Limit: 1})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if _, exists := res.Value["next_cursor"]; exists {
		t.Fatalf("next_cursor should be omitted on final page: %+v", res.Value)
	}
	if res.Value["items"].([]any)[0].(map[string]any)["flag_status"] != "notFlagged" {
		t.Fatalf("items=%+v", res.Value["items"])
	}

	for _, cursor := range []string{"abc", "-1", "1.5", "+1", "1 2"} {
		bad := ListMail(ListMailOptions{Limit: 1, Cursor: cursor})
		if bad.OK || bad.Err.Code != "INVALID_INPUT" {
			t.Fatalf("cursor %q res=%+v", cursor, bad)
		}
	}
}

func TestSearchMailFolderCursorAndURLValidation(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	var captured *http.Request
	responseBody := `{"value":[{"id":"m1","flag":{"flagStatus":"flagged"}}],"@odata.nextLink":"https://graph.microsoft.com/v1.0/me/mailFolders/Archive/messages?$skiptoken=next"}`
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		captured = req
		return apiIssueJSONResponse(req, 200, responseBody), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	res := SearchMail(SearchMailOptions{Query: "hello", Folder: "Archive", Limit: 5})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if captured.URL.Path != "/v1.0/me/mailFolders/Archive/messages" {
		t.Fatalf("path=%s", captured.URL.Path)
	}
	if !strings.Contains(captured.URL.RawQuery, "flag") || !strings.Contains(captured.URL.RawQuery, "%24search=%22hello%22") {
		t.Fatalf("query=%s", captured.URL.RawQuery)
	}
	if res.Value["next_cursor"] != "https://graph.microsoft.com/v1.0/me/mailFolders/Archive/messages?$skiptoken=next" {
		t.Fatalf("next_cursor=%v", res.Value["next_cursor"])
	}
	if res.Value["items"].([]any)[0].(map[string]any)["flag_status"] != "flagged" {
		t.Fatalf("items=%+v", res.Value["items"])
	}

	cursor := "https://outlook.office.com/api/v2.0/me/messages?$skiptoken=page2"
	responseBody = `{"value":[{"id":"m2"}]}`
	res = SearchMail(SearchMailOptions{Query: "hello", Cursor: cursor})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if captured.URL.String() != cursor {
		t.Fatalf("cursor request url=%s", captured.URL.String())
	}
	if _, exists := res.Value["next_cursor"]; exists {
		t.Fatalf("next_cursor should be omitted: %+v", res.Value)
	}

	responseBody = `{"value":[]}`
	res = SearchMail(SearchMailOptions{Query: "hello"})
	if !res.OK || captured.URL.Path != "/v1.0/me/messages" {
		t.Fatalf("res=%+v path=%v", res, captured.URL)
	}

	for _, badCursor := range []string{
		"not-a-url",
		"http://graph.microsoft.com/v1.0/me/messages",
		"https://evil.example.com/v1.0/me/messages",
		"https://graph.microsoft.com.evil.example/v1.0/me/messages",
		"https://evilgraph.microsoft.com/v1.0/me/messages",
	} {
		bad := SearchMail(SearchMailOptions{Query: "hello", Cursor: badCursor})
		if bad.OK || bad.Err.Code != "INVALID_INPUT" {
			t.Fatalf("cursor %q res=%+v", badCursor, bad)
		}
	}
}

func TestListEventsResolvesCalendarAndReturnsNotFound(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Calendars.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	var viewPaths []string
	var calendarListCalls int
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		if req.URL.Path == "/v1.0/me/calendars" {
			calendarListCalls++
			if !strings.Contains(req.URL.RawQuery, "isDefault") {
				t.Fatalf("calendar select missing isDefault: %s", req.URL.RawQuery)
			}
			return apiIssueJSONResponse(req, 200, `{"value":[{"id":"cal-1","name":"Work","isDefault":true},{"id":"cal-2","name":"Family","isDefault":false}]}`), nil
		}
		viewPaths = append(viewPaths, req.URL.Path)
		return apiIssueJSONResponse(req, 200, `{"value":[{"id":"e1","subject":"Standup","start":{"dateTime":"2026-12-16T09:00:00Z"},"end":{"dateTime":"2026-12-16T09:30:00Z"}}]}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	res := ListEvents(ListEventsOptions{DaysAhead: 7, DaysBack: 0, Limit: 10, Calendar: "work"})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if len(viewPaths) != 1 || viewPaths[0] != "/v1.0/me/calendars/cal-1/calendarView" {
		t.Fatalf("viewPaths=%v", viewPaths)
	}
	if len(res.Value) != 1 || res.Value[0].(map[string]any)["entry_id"] != "e1" {
		t.Fatalf("events=%+v", res.Value)
	}

	res = ListEvents(ListEventsOptions{DaysAhead: 7, Limit: 10, Calendar: "cal-2"})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if viewPaths[len(viewPaths)-1] != "/v1.0/me/calendars/cal-2/calendarView" {
		t.Fatalf("viewPaths=%v", viewPaths)
	}

	viewCountBefore := len(viewPaths)
	res = ListEvents(ListEventsOptions{DaysAhead: 7, Limit: 10, Calendar: "Missing"})
	if res.OK || res.Err.Code != "NOT_FOUND" {
		t.Fatalf("res=%+v", res)
	}
	if len(viewPaths) != viewCountBefore {
		t.Fatalf("unexpected calendarView call: %v", viewPaths)
	}

	res = ListEvents(ListEventsOptions{DaysAhead: 7, Limit: 10})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if viewPaths[len(viewPaths)-1] != "/v1.0/me/calendarView" {
		t.Fatalf("viewPaths=%v", viewPaths)
	}
	if calendarListCalls != 3 {
		t.Fatalf("calendarListCalls=%d", calendarListCalls)
	}
}

func TestRespondMeetingValidatesResponse(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Calendars.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	calls := 0
	var capturedPath string
	var capturedBody map[string]any
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		calls++
		capturedPath = req.URL.Path
		data, _ := io.ReadAll(req.Body)
		_ = json.Unmarshal(data, &capturedBody)
		return apiIssueJSONResponse(req, 200, `{}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	bad := RespondMeeting(RespondMeetingOptions{EntryID: "ev1", Response: "maybe"})
	if bad.OK || bad.Err.Code != "INVALID_INPUT" || calls != 0 {
		t.Fatalf("bad=%+v calls=%d", bad, calls)
	}
	res := RespondMeeting(RespondMeetingOptions{EntryID: "ev1", Response: "tentative", SendResponse: apiIssueBoolPtr(false), Comment: "maybe later"})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if capturedPath != "/v1.0/me/events/ev1/tentativelyAccept" {
		t.Fatalf("path=%s", capturedPath)
	}
	if capturedBody["sendResponse"] != false || capturedBody["comment"] != "maybe later" {
		t.Fatalf("body=%+v", capturedBody)
	}
}

func apiIssueBoolPtr(v bool) *bool { return &v }

func TestFlagMailValidatesStatus(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	calls := 0
	var capturedBody map[string]any
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		calls++
		data, _ := io.ReadAll(req.Body)
		_ = json.Unmarshal(data, &capturedBody)
		return apiIssueJSONResponse(req, 200, `{}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	bad := FlagMail("m1", "bogus")
	if bad.OK || bad.Err.Code != "INVALID_INPUT" || calls != 0 {
		t.Fatalf("bad=%+v calls=%d", bad, calls)
	}
	res := FlagMail("m1", "notFlagged")
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	flag := capturedBody["flag"].(map[string]any)
	if flag["flagStatus"] != "notFlagged" {
		t.Fatalf("body=%+v", capturedBody)
	}
}

func TestFindFreeslotsPropagatesAPIError(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Calendars.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		return apiIssueJSONResponse(req, 403, `{"error":{"message":"Forbidden"}}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	res := FindFreeslots(FindFreeslotsOptions{DurationMinutes: 30, DaysAhead: 7, Limit: 10, Attendees: []string{"a@example.com"}})
	if res.OK || res.Err == nil {
		t.Fatalf("res=%+v", res)
	}
	if res.Err.Code == "OK" || res.Err.Message == "" {
		t.Fatalf("err=%+v", res.Err)
	}
}

func TestDownloadAttachmentRejectsUnsafeNamesAndFallsBack(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	attachmentName := "../evil.txt"
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		encodedName, _ := json.Marshal(attachmentName)
		return apiIssueJSONResponse(req, 200, `{"value":[{"name":`+string(encodedName)+`,"contentBytes":"aGk=","size":2}]}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	for _, unsafeName := range []string{"../evil.txt", "/abs.txt", `sub\file.txt`, ".", "..", "bad\x00name.txt"} {
		attachmentName = unsafeName
		destDir := t.TempDir()
		res := DownloadAttachment(DownloadAttachmentOptions{EntryID: "m1", Index: 0, DestDir: destDir})
		if res.OK || res.Err.Code != "INVALID_INPUT" {
			t.Fatalf("name %q res=%+v", unsafeName, res)
		}
		entries, err := os.ReadDir(destDir)
		if err != nil || len(entries) != 0 {
			t.Fatalf("name %q wrote files: %v err=%v", unsafeName, entries, err)
		}
	}

	attachmentName = "   "
	destDir := t.TempDir()
	res := DownloadAttachment(DownloadAttachmentOptions{EntryID: "m1", Index: 0, DestDir: destDir})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if res.Value["name"] != "attachment_0" {
		t.Fatalf("value=%+v", res.Value)
	}
	path := res.Value["path"].(string)
	expected := filepath.Join(destDir, "attachment_0")
	if path != expected {
		t.Fatalf("path=%s expected=%s", path, expected)
	}
	data, err := os.ReadFile(expected)
	if err != nil || string(data) != "hi" {
		t.Fatalf("data=%q err=%v", data, err)
	}
}

func TestCreateDraftValidatesAttachmentsBeforeCreatingDraft(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	calls := 0
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		calls++
		return apiIssueJSONResponse(req, 200, `{"id":"d1"}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	missingPath := filepath.Join(t.TempDir(), "missing.txt")
	res := CreateDraft(CreateDraftOptions{To: []string{"a@example.com"}, Subject: "S", Body: "B", Attachments: []string{missingPath}})
	if res.OK || res.Err.Code != "INVALID_INPUT" || calls != 0 {
		t.Fatalf("res=%+v calls=%d", res, calls)
	}

	dirPath := t.TempDir()
	res = CreateDraft(CreateDraftOptions{To: []string{"a@example.com"}, Subject: "S", Body: "B", Attachments: []string{dirPath}})
	if res.OK || res.Err.Code != "INVALID_INPUT" || calls != 0 {
		t.Fatalf("dir res=%+v calls=%d", res, calls)
	}

	goodFile := filepath.Join(t.TempDir(), "note.txt")
	if err := os.WriteFile(goodFile, []byte("hello"), 0o644); err != nil {
		t.Fatal(err)
	}
	res = CreateDraft(CreateDraftOptions{To: []string{"a@example.com"}, Subject: "S", Body: "B", Attachments: []string{goodFile, missingPath}})
	if res.OK || res.Err.Code != "INVALID_INPUT" || calls != 0 {
		t.Fatalf("partial missing res=%+v calls=%d", res, calls)
	}
}

func TestCreateDraftUploadsAttachmentsAndPropagatesFailure(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	attachmentFile := filepath.Join(t.TempDir(), "note.txt")
	if err := os.WriteFile(attachmentFile, []byte("hello"), 0o644); err != nil {
		t.Fatal(err)
	}
	var uploadBody map[string]any
	uploadStatus := 200
	calls := 0
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		calls++
		if req.URL.Path == "/v1.0/me/messages" {
			return apiIssueJSONResponse(req, 200, `{"id":"d1"}`), nil
		}
		if req.URL.Path == "/v1.0/me/messages/d1/attachments" {
			data, _ := io.ReadAll(req.Body)
			_ = json.Unmarshal(data, &uploadBody)
			if uploadStatus != 200 {
				return apiIssueJSONResponse(req, uploadStatus, `{"error":{"message":"upload rejected"}}`), nil
			}
			return apiIssueJSONResponse(req, 200, `{"id":"att1"}`), nil
		}
		t.Fatalf("unexpected path %s", req.URL.Path)
		return nil, nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	res := CreateDraft(CreateDraftOptions{To: []string{"a@example.com"}, Subject: "S", Body: "B", Attachments: []string{attachmentFile}})
	if !res.OK || res.Value["entry_id"] != "d1" {
		t.Fatalf("res=%+v", res)
	}
	expectedBytes := base64.StdEncoding.EncodeToString([]byte("hello"))
	if uploadBody["name"] != "note.txt" || uploadBody["contentBytes"] != expectedBytes {
		t.Fatalf("uploadBody=%+v", uploadBody)
	}

	uploadStatus = 400
	res = CreateDraft(CreateDraftOptions{To: []string{"a@example.com"}, Subject: "S", Body: "B", Attachments: []string{attachmentFile}})
	if res.OK || res.Err == nil {
		t.Fatalf("res=%+v", res)
	}
	if calls != 4 {
		t.Fatalf("calls=%d", calls)
	}
}

func TestCreateDraftAndSendDraftUseFromMailbox(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	var capturedPath string
	var capturedBody map[string]any
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		capturedPath = req.URL.Path
		if req.Body != nil {
			data, _ := io.ReadAll(req.Body)
			_ = json.Unmarshal(data, &capturedBody)
		}
		return apiIssueJSONResponse(req, 200, `{"id":"d1"}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	res := CreateDraft(CreateDraftOptions{To: []string{"a@example.com"}, Subject: "S", Body: "B", FromMailbox: "shared@contoso.com"})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if capturedPath != "/v1.0/users/shared@contoso.com/messages" {
		t.Fatalf("path=%s", capturedPath)
	}
	from := capturedBody["from"].(map[string]any)["emailAddress"].(map[string]any)
	if from["address"] != "shared@contoso.com" {
		t.Fatalf("body=%+v", capturedBody)
	}

	sent := SendDraft("d1", "shared@contoso.com")
	if !sent.OK {
		t.Fatalf("sent=%+v", sent)
	}
	if capturedPath != "/v1.0/users/shared@contoso.com/messages/d1/send" {
		t.Fatalf("path=%s", capturedPath)
	}
}

func TestCreateDraftExchangeRestFromMailboxMapsPascalCase(t *testing.T) {
	setupAPISession(t, makeTestJWT("https://outlook.office.com/", "Mail.ReadWrite", 3600), "")
	oldTransport := http.DefaultTransport
	var capturedBody map[string]any
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		data, _ := io.ReadAll(req.Body)
		_ = json.Unmarshal(data, &capturedBody)
		return apiIssueJSONResponse(req, 200, `{"Id":"draft-ex"}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })
	res := CreateDraft(CreateDraftOptions{To: []string{"a@example.com"}, Subject: "S", Body: "B", FromMailbox: "shared@contoso.com"})
	if !res.OK || res.Value["entry_id"] != "draft-ex" {
		t.Fatalf("res=%+v", res)
	}
	from := capturedBody["From"].(map[string]any)["EmailAddress"].(map[string]any)
	if from["Address"] != "shared@contoso.com" {
		t.Fatalf("body=%+v", capturedBody)
	}
}

func TestDeleteMailMovesToDeletedItemsOrDeletesPermanently(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	type call struct {
		method string
		path   string
		body   map[string]any
	}
	var calls []call
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		c := call{method: req.Method, path: req.URL.Path}
		if req.Body != nil {
			data, _ := io.ReadAll(req.Body)
			_ = json.Unmarshal(data, &c.body)
		}
		calls = append(calls, c)
		return apiIssueJSONResponse(req, 200, `{}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	res := DeleteMail("m1", false)
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 1 || calls[0].method != "POST" || calls[0].path != "/v1.0/me/messages/m1/move" {
		t.Fatalf("calls=%+v", calls)
	}
	if calls[0].body["destinationId"] != "deleteditems" {
		t.Fatalf("body=%+v", calls[0].body)
	}

	res = DeleteMail("m2", true)
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 2 || calls[1].method != "POST" || calls[1].path != "/v1.0/me/messages/m2/permanentDelete" {
		t.Fatalf("calls=%+v", calls)
	}
	if len(calls[1].body) != 0 {
		t.Fatalf("delete body=%+v", calls[1].body)
	}
}

func TestUpdateDraftPatchesOnlySuppliedFields(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	type call struct {
		method string
		path   string
		body   map[string]any
	}
	var calls []call
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		c := call{method: req.Method, path: req.URL.Path}
		if req.Body != nil {
			data, _ := io.ReadAll(req.Body)
			_ = json.Unmarshal(data, &c.body)
		}
		calls = append(calls, c)
		return apiIssueJSONResponse(req, 200, `{}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	empty := UpdateDraft(UpdateDraftOptions{EntryID: "d1"})
	if empty.OK || empty.Err.Code != "INVALID_INPUT" || len(calls) != 0 {
		t.Fatalf("empty=%+v calls=%d", empty, len(calls))
	}

	subject := "Updated"
	body := "<p>Hi</p>"
	res := UpdateDraft(UpdateDraftOptions{
		EntryID: "d1",
		HasTo:   true,
		To:      []string{"a@example.com", "b@example.com"},
		Subject: &subject,
		Body:    &body,
		HTML:    true,
	})
	if !res.OK || res.Value["entry_id"] != "d1" {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 1 || calls[0].method != "PATCH" || calls[0].path != "/v1.0/me/messages/d1" {
		t.Fatalf("calls=%+v", calls)
	}
	payload := calls[0].body
	if payload["subject"] != "Updated" {
		t.Fatalf("payload=%+v", payload)
	}
	if _, exists := payload["ccRecipients"]; exists {
		t.Fatalf("ccRecipients should be omitted: %+v", payload)
	}
	if _, exists := payload["bccRecipients"]; exists {
		t.Fatalf("bccRecipients should be omitted: %+v", payload)
	}
	to := payload["toRecipients"].([]any)
	if len(to) != 2 {
		t.Fatalf("to=%+v", to)
	}
	firstTo := to[0].(map[string]any)["emailAddress"].(map[string]any)
	if firstTo["address"] != "a@example.com" {
		t.Fatalf("to=%+v", to)
	}
	bodyPayload := payload["body"].(map[string]any)
	if bodyPayload["contentType"] != "html" || bodyPayload["content"] != "<p>Hi</p>" {
		t.Fatalf("body=%+v", bodyPayload)
	}

	res = UpdateDraft(UpdateDraftOptions{EntryID: "d2", FromMailbox: "shared@contoso.com", HasCc: true, Cc: []string{"c@example.com"}})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if calls[1].method != "PATCH" || calls[1].path != "/v1.0/users/shared@contoso.com/messages/d2" {
		t.Fatalf("call=%+v", calls[1])
	}
	if _, exists := calls[1].body["subject"]; exists {
		t.Fatalf("subject should be omitted: %+v", calls[1].body)
	}
	ccPayload := calls[1].body["ccRecipients"].([]any)
	if len(ccPayload) != 1 || ccPayload[0].(map[string]any)["emailAddress"].(map[string]any)["address"] != "c@example.com" {
		t.Fatalf("cc=%+v", ccPayload)
	}
}

func TestDeleteDraftUsesMailboxPrefix(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	var method, path string
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		method, path = req.Method, req.URL.Path
		return apiIssueJSONResponse(req, 200, `{}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	res := DeleteDraft("d1", "shared@contoso.com")
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if method != "DELETE" || path != "/v1.0/users/shared@contoso.com/messages/d1" {
		t.Fatalf("method=%s path=%s", method, path)
	}

	res = DeleteDraft("d2", "")
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if method != "DELETE" || path != "/v1.0/me/messages/d2" {
		t.Fatalf("method=%s path=%s", method, path)
	}
}

func TestForwardMailCreatesDraftSetsRecipientsAndSends(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	type call struct {
		method string
		path   string
		body   map[string]any
	}
	var calls []call
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		c := call{method: req.Method, path: req.URL.Path}
		if req.Body != nil {
			data, _ := io.ReadAll(req.Body)
			_ = json.Unmarshal(data, &c.body)
		}
		calls = append(calls, c)
		if strings.HasSuffix(req.URL.Path, "/createForward") {
			return apiIssueJSONResponse(req, 201, `{"id":"f1"}`), nil
		}
		return apiIssueJSONResponse(req, 200, `{}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	res := ForwardMail(ForwardMailOptions{EntryID: "m1", To: []string{"a@example.com"}})
	if !res.OK || res.Value["entry_id"] != "f1" || res.Value["sent"] != false {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 2 {
		t.Fatalf("calls=%+v", calls)
	}
	if calls[0].method != "POST" || calls[0].path != "/v1.0/me/messages/m1/createForward" {
		t.Fatalf("calls=%+v", calls)
	}
	if len(calls[0].body) != 0 {
		t.Fatalf("no body expected when comment absent: %+v", calls[0].body)
	}
	if calls[1].method != "PATCH" || calls[1].path != "/v1.0/me/messages/f1" {
		t.Fatalf("calls=%+v", calls)
	}
	to := calls[1].body["toRecipients"].([]any)
	if len(to) != 1 || to[0].(map[string]any)["emailAddress"].(map[string]any)["address"] != "a@example.com" {
		t.Fatalf("to=%+v", to)
	}

	calls = nil
	res = ForwardMail(ForwardMailOptions{EntryID: "m1", To: []string{"a@example.com", "b@example.com"}, Body: "FYI", Send: true})
	if !res.OK || res.Value["sent"] != true {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 3 {
		t.Fatalf("calls=%+v", calls)
	}
	if calls[0].body["comment"] != "FYI" {
		t.Fatalf("create body=%+v", calls[0].body)
	}
	if calls[2].method != "POST" || calls[2].path != "/v1.0/me/messages/f1/send" {
		t.Fatalf("calls=%+v", calls)
	}
}

func TestUpdateDeleteCancelEventPayloads(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Calendars.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	type call struct {
		method string
		path   string
		body   map[string]any
	}
	var calls []call
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		c := call{method: req.Method, path: req.URL.Path}
		if req.Body != nil {
			data, _ := io.ReadAll(req.Body)
			_ = json.Unmarshal(data, &c.body)
		}
		calls = append(calls, c)
		return apiIssueJSONResponse(req, 200, `{}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	empty := UpdateEvent(UpdateEventOptions{EntryID: "e1"})
	if empty.OK || empty.Err.Code != "INVALID_INPUT" || len(calls) != 0 {
		t.Fatalf("empty=%+v calls=%d", empty, len(calls))
	}

	subject := "Updated"
	start := "2026-12-17T09:00:00Z"
	attendees := []string{"a@example.com"}
	res := UpdateEvent(UpdateEventOptions{EntryID: "e1", Subject: &subject, Start: &start, Attendees: &attendees})
	if !res.OK || res.Value["entry_id"] != "e1" {
		t.Fatalf("res=%+v", res)
	}
	if len(calls) != 1 || calls[0].method != "PATCH" || calls[0].path != "/v1.0/me/events/e1" {
		t.Fatalf("calls=%+v", calls)
	}
	payload := calls[0].body
	if payload["subject"] != "Updated" {
		t.Fatalf("payload=%+v", payload)
	}
	startPayload := payload["start"].(map[string]any)
	if startPayload["dateTime"] != start || startPayload["timeZone"] != "UTC" {
		t.Fatalf("start=%+v", startPayload)
	}
	for _, absent := range []string{"end", "location", "body"} {
		if _, exists := payload[absent]; exists {
			t.Fatalf("%s should be omitted: %+v", absent, payload)
		}
	}
	list := payload["attendees"].([]any)
	if len(list) != 1 {
		t.Fatalf("attendees=%+v", list)
	}
	att := list[0].(map[string]any)
	if att["type"] != "required" || att["emailAddress"].(map[string]any)["address"] != "a@example.com" {
		t.Fatalf("attendee=%+v", att)
	}

	deleteRes := DeleteEvent("e2")
	if !deleteRes.OK {
		t.Fatalf("res=%+v", deleteRes)
	}
	if calls[1].method != "DELETE" || calls[1].path != "/v1.0/me/events/e2" {
		t.Fatalf("call=%+v", calls[1])
	}

	cancelRes := CancelEvent(CancelEventOptions{EntryID: "e3", Comment: "Not needed"})
	if !cancelRes.OK {
		t.Fatalf("res=%+v", cancelRes)
	}
	if calls[2].method != "POST" || calls[2].path != "/v1.0/me/events/e3/cancel" || calls[2].body["comment"] != "Not needed" {
		t.Fatalf("call=%+v", calls[2])
	}

	cancelRes = CancelEvent(CancelEventOptions{EntryID: "e4"})
	if !cancelRes.OK {
		t.Fatalf("res=%+v", cancelRes)
	}
	if calls[3].method != "POST" || calls[3].path != "/v1.0/me/events/e4/cancel" || len(calls[3].body) != 0 {
		t.Fatalf("call=%+v", calls[3])
	}
}

func TestListCalendarsReturnsFlagsAndMapsPascalCase(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Calendars.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	var captured *http.Request
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		captured = req
		return apiIssueJSONResponse(req, 200, `{"value":[{"id":"cal-1","name":"Work","isDefault":true},{"Id":"cal-2","Name":"Family","IsDefault":false}]}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	res := ListCalendars()
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if captured.URL.Path != "/v1.0/me/calendars" {
		t.Fatalf("path=%s", captured.URL.Path)
	}
	if !strings.Contains(captured.URL.RawQuery, "%24select=id%2Cname%2CisDefault") {
		t.Fatalf("query=%s", captured.URL.RawQuery)
	}
	if len(res.Value) != 2 {
		t.Fatalf("calendars=%+v", res.Value)
	}
	first := res.Value[0].(map[string]any)
	if first["id"] != "cal-1" || first["name"] != "Work" || first["is_default"] != true {
		t.Fatalf("first=%+v", first)
	}
	second := res.Value[1].(map[string]any)
	if second["id"] != "cal-2" || second["name"] != "Family" || second["is_default"] != false {
		t.Fatalf("second=%+v", second)
	}
}

func TestReadMailIncludesFlagStatus(t *testing.T) {
	setupAPISession(t, "", makeTestJWT("https://graph.microsoft.com", "Mail.ReadWrite", 3600))
	oldTransport := http.DefaultTransport
	http.DefaultTransport = roundTripperFunc(func(req *http.Request) (*http.Response, error) {
		return apiIssueJSONResponse(req, 200, `{"id":"m1","subject":"Flagged","flag":{"flagStatus":"flagged"},"body":{"contentType":"text","content":"Hi"},"attachments":[]}`), nil
	})
	t.Cleanup(func() { http.DefaultTransport = oldTransport })

	res := ReadMail(ReadMailOptions{EntryID: "m1"})
	if !res.OK {
		t.Fatalf("res=%+v", res)
	}
	if res.Value["flag_status"] != "flagged" {
		t.Fatalf("value=%+v", res.Value)
	}
}
