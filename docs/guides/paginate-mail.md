# Paginate large mail folders and search results

Fetch every matching message across multiple pages using [`list_mail`](../reference/tools.md#list_mail) or [`search_mail`](../reference/tools.md#search_mail) without skipping or duplicating items.

This guide assumes you understand [Pagination and cursors](../learn.md#pagination-and-cursors).

## 1. Request the first page

Call [`list_mail`](../reference/tools.md#list_mail) with a `limit`. Its `next_cursor` is a stringified non-negative integer skip offset.

```json
{
  "folder": "inbox",
  "limit": 20,
  "sort": "newest"
}
```

## 2. Check `truncated` and `next_cursor`

If the response includes `"truncated": true`, read the `next_cursor` string and pass it back with the same filter arguments.

```json
{
  "folder": "inbox",
  "limit": 20,
  "sort": "newest",
  "cursor": "<next_cursor>"
}
```

## 3. Repeat until `truncated` is `false`

Stop when `truncated` is `false` and `next_cursor` is omitted. The same pattern applies to [`search_mail`](../reference/tools.md#search_mail), whose `next_cursor` is instead an opaque HTTPS Graph next-link URL.

## Complete example

```go
import (
	"time"

	"github.com/t128n/msoutlook-mcp/internal/config"
	"github.com/t128n/msoutlook-mcp/internal/tools"
)

func fetchAllInboxPages() []any {
	registry := tools.CreateTools(tools.ToolContext{
		Guardrails: config.NewGuardrails(config.DefaultConfig),
		Paths:      config.DefaultPaths(),
		Version:    "0.3.1",
		Now:        time.Now,
	})

	var cursor string
	pages := make([]any, 0)
	for {
		args := map[string]any{"folder": "inbox", "limit": 20}
		if cursor != "" {
			args["cursor"] = cursor
		}
		res := registry.Call("list_mail", args)
		if res.IsError {
			break
		}
		data, _ := res.Data.(map[string]any)
		items, _ := data["items"].([]any)
		pages = append(pages, items...)
		truncated, _ := data["truncated"].(bool)
		if !truncated {
			break
		}
		cursor, _ = data["next_cursor"].(string)
		if cursor == "" {
			break
		}
	}
	return pages
}
```
