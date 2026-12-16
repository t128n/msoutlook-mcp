// Command smoke runs a manual smoke test against a running HTTP MCP endpoint and
// a real test mailbox. It never sends and never changes a rule unless asked.
package main

import (
	"bytes"
	"encoding/json"
	"fmt"
	"io"
	"net/http"
	"os"
	"strings"
	"time"

	"github.com/t128n/msoutlook-mcp/internal/config"
)

type rpcClient struct {
	url    string
	token  string
	nextID int
	client *http.Client
}

func (c *rpcClient) call(method string, params map[string]any, name string) (any, error) {
	c.nextID++
	body, _ := json.Marshal(map[string]any{"jsonrpc": "2.0", "id": c.nextID, "method": method, "params": params})
	req, err := http.NewRequest(http.MethodPost, c.url, bytes.NewReader(body))
	if err != nil {
		return nil, err
	}
	req.Header.Set("Authorization", "Bearer "+c.token)
	req.Header.Set("Content-Type", "application/json")
	if name != "" {
		req.Header.Set("mcp-name", name)
	}
	resp, err := c.client.Do(req)
	if err != nil {
		return nil, fmt.Errorf("%s: %w", method, err)
	}
	defer resp.Body.Close()
	if resp.StatusCode < 200 || resp.StatusCode >= 300 {
		return nil, fmt.Errorf("%s: HTTP %d", method, resp.StatusCode)
	}
	var decoded struct {
		Error  *struct{ Message string } `json:"error"`
		Result any                       `json:"result"`
	}
	if err := json.NewDecoder(resp.Body).Decode(&decoded); err != nil {
		return nil, err
	}
	if decoded.Error != nil {
		return nil, fmt.Errorf("%s: %s", method, decoded.Error.Message)
	}
	return decoded.Result, nil
}

func (c *rpcClient) callTool(name string, args map[string]any) (map[string]any, error) {
	raw, err := c.call("tools/call", map[string]any{"name": name, "arguments": args}, name)
	if err != nil {
		return nil, err
	}
	result, _ := raw.(map[string]any)
	if structured, ok := result["structuredContent"].(map[string]any); ok {
		return structured, nil
	}
	content, _ := result["content"].([]any)
	text := "{}"
	if len(content) > 0 {
		if first, ok := content[0].(map[string]any); ok {
			if s, ok := first["text"].(string); ok {
				text = s
			}
		}
	}
	var data map[string]any
	_ = json.Unmarshal([]byte(text), &data)
	if result["isError"] == true {
		rawData, _ := json.Marshal(data)
		return nil, fmt.Errorf("%s: %s", name, rawData)
	}
	return data, nil
}

func main() {
	args := map[string]bool{}
	for _, arg := range os.Args[1:] {
		args[arg] = true
	}
	if args["--help"] || args["-h"] {
		fmt.Println(`Usage: go run ./cmd/smoke [--writes] [--send] [--rules]

Environment:
  MSOUTLOOK_MCP_URL    default http://127.0.0.1:28471/mcp
  MSOUTLOOK_MCP_TOKEN  default: the token file in the app data folder
  SMOKE_TO             required for --writes
  SMOKE_QUERY          optional search term for search_mail
  SMOKE_CONTACT        optional name or address for search_contacts
  SMOKE_ATTENDEE       optional attendee for find_freeslots_multi
  SMOKE_ALLOW_SEND     must be 1 for --send`)
		return
	}
	url := os.Getenv("MSOUTLOOK_MCP_URL")
	if url == "" {
		url = "http://127.0.0.1:28471/mcp"
	}
	token := os.Getenv("MSOUTLOOK_MCP_TOKEN")
	if token == "" {
		var err error
		token, err = config.ReadToken(config.DefaultPaths())
		if err != nil {
			fmt.Fprintln(os.Stderr, "No token:", err)
			os.Exit(1)
		}
	}
	healthURL := strings.TrimSuffix(url, "/mcp") + "/health"
	client := &rpcClient{url: url, token: token, client: &http.Client{Timeout: 60 * time.Second}}
	failures := 0
	step := func(name string, fn func() error) {
		if err := fn(); err != nil {
			failures++
			fmt.Printf("FAIL  %s: %v\n", name, err)
		} else {
			fmt.Printf("ok    %s\n", name)
		}
	}
	fmt.Printf("msoutlook-mcp smoke: %s\n", url)
	step("health", func() error {
		resp, err := client.client.Get(healthURL)
		if err != nil {
			return err
		}
		defer resp.Body.Close()
		if resp.StatusCode < 200 || resp.StatusCode >= 300 {
			return fmt.Errorf("HTTP %d", resp.StatusCode)
		}
		body, _ := io.ReadAll(resp.Body)
		fmt.Println("     ", string(body))
		return nil
	})
	step("tools/list", func() error {
		raw, err := client.call("tools/list", map[string]any{}, "")
		if err != nil {
			return err
		}
		result, _ := raw.(map[string]any)
		tools, _ := result["tools"].([]any)
		if len(tools) != 29 {
			return fmt.Errorf("expected 29 tools, got %d", len(tools))
		}
		return nil
	})
	var who map[string]any
	step("whoami", func() error {
		data, err := client.callTool("whoami", map[string]any{})
		if err != nil {
			return err
		}
		who = data
		return nil
	})
	if who != nil {
		fmt.Printf("       unread %v\n", who["inbox_unread"])
	}
	step("list_folders", func() error {
		folders, err := client.callTool("list_folders", map[string]any{"max_depth": 2})
		if err != nil {
			return err
		}
		_ = folders
		return nil
	})
	var mail map[string]any
	step("list_mail", func() error {
		data, err := client.callTool("list_mail", map[string]any{"limit": 1})
		if err != nil {
			return err
		}
		mail = data
		return nil
	})
	if items, ok := mail["items"].([]any); ok && len(items) > 0 {
		if first, ok := items[0].(map[string]any); ok {
			step("read_mail", func() error {
				_, err := client.callTool("read_mail", map[string]any{"entry_id": first["entry_id"], "max_body_bytes": 2000})
				return err
			})
		}
	}
	if query := os.Getenv("SMOKE_QUERY"); query != "" {
		step("search_mail", func() error {
			_, err := client.callTool("search_mail", map[string]any{"query": query, "limit": 3})
			return err
		})
	}
	var events map[string]any
	step("list_events", func() error {
		data, err := client.callTool("list_events", map[string]any{"days_ahead": 2, "limit": 3})
		if err != nil {
			return err
		}
		events = data
		return nil
	})
	if evs, ok := events["events"].([]any); ok && len(evs) > 0 {
		if first, ok := evs[0].(map[string]any); ok {
			step("read_event", func() error {
				_, err := client.callTool("read_event", map[string]any{"entry_id": first["entry_id"]})
				return err
			})
		}
	}
	step("find_freeslots", func() error {
		_, err := client.callTool("find_freeslots", map[string]any{"duration_minutes": 30, "days_ahead": 2, "limit": 3})
		return err
	})
	if attendee := os.Getenv("SMOKE_ATTENDEE"); attendee != "" {
		step("find_freeslots_multi", func() error {
			_, err := client.callTool("find_freeslots_multi", map[string]any{"attendees": attendee, "duration_minutes": 30, "days_ahead": 2, "limit": 3})
			return err
		})
	}
	step("guardrails_status", func() error {
		data, err := client.callTool("guardrails_status", map[string]any{})
		if err != nil {
			return err
		}
		if _, ok := data["allow_send_direct"].(bool); !ok {
			return fmt.Errorf("missing allow_send_direct")
		}
		return nil
	})
	step("list_rules", func() error {
		_, err := client.callTool("list_rules", map[string]any{})
		return err
	})
	if contact := os.Getenv("SMOKE_CONTACT"); contact != "" {
		step("search_contacts", func() error {
			_, err := client.callTool("search_contacts", map[string]any{"query": contact, "limit": 5})
			return err
		})
	}
	if args["--rules"] {
		name := "msoutlook-mcp smoke " + time.Now().UTC().Format(time.RFC3339)
		step("create_rule", func() error {
			_, err := client.callTool("create_rule", map[string]any{
				"name":       name,
				"conditions": map[string]any{"subjectContains": []string{"msoutlook-mcp-smoke"}},
				"actions":    map[string]any{"assignCategories": []string{"msoutlook-mcp-smoke"}, "stopProcessingRules": true},
				"confirm":    true,
			})
			return err
		})
		step("delete_rule", func() error {
			_, err := client.callTool("delete_rule", map[string]any{"rule_id": name, "confirm": true})
			return err
		})
	}
	if args["--writes"] {
		to := os.Getenv("SMOKE_TO")
		if to == "" {
			fmt.Println("FAIL  --writes needs SMOKE_TO")
			failures++
		} else {
			var draft map[string]any
			step("create_draft", func() error {
				data, err := client.callTool("create_draft", map[string]any{
					"to": to, "subject": "msoutlook-mcp smoke test",
					"body": "This draft was created by the msoutlook-mcp smoke test. Delete it if not needed.",
				})
				draft = data
				return err
			})
			if args["--send"] {
				if os.Getenv("SMOKE_ALLOW_SEND") != "1" {
					fmt.Println("FAIL  --send needs SMOKE_ALLOW_SEND=1")
					failures++
				} else if draft != nil {
					step("send_draft", func() error {
						_, err := client.callTool("send_draft", map[string]any{"entry_id": draft["entry_id"], "confirm": true})
						return err
					})
				}
			}
		}
	}
	if failures == 0 {
		fmt.Println("\nall smoke checks passed")
		return
	}
	fmt.Printf("\n%d smoke check(s) failed\n", failures)
	os.Exit(1)
}
