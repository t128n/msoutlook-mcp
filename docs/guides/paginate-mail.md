# Paginate large mail folders and search results

Fetch every matching message across multiple pages using [`list_mail`](../reference/tools.md#list_mail) or [`search_mail`](../reference/tools.md#search_mail) without skipping or duplicating items.

This guide assumes you understand [Pagination and cursors](../learn.md#pagination-and-cursors).

## 1. Request the first page

Call [`list_mail`](../reference/tools.md#list_mail) with a `limit`.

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

Stop when `truncated` is `false` and `next_cursor` is omitted. The same pattern applies to [`search_mail`](../reference/tools.md#search_mail).

## Complete example

```ts
import { createTools } from '../../src/tools/index.js';
import { Guardrails } from '../../src/config/guardrails.js';
import { DEFAULT_CONFIG } from '../../src/config/config.js';
import { appPaths } from '../../src/config/paths.js';

async function fetchAllInboxPages() {
  const registry = createTools({
    guardrails: new Guardrails(DEFAULT_CONFIG),
    paths: appPaths(),
    version: '0.3.1',
    now: () => new Date(),
  });

  let cursor: string | undefined;
  const pages: unknown[] = [];

  do {
    const res = await registry.call('list_mail', {
      folder: 'inbox',
      limit: 20,
      ...(cursor ? { cursor } : {}),
    });
    if (res.isError) break;
    const data = res.data as { items?: unknown[]; truncated?: boolean; next_cursor?: string };
    pages.push(...(data.items ?? []));
    cursor = data.truncated ? data.next_cursor : undefined;
  } while (cursor);

  return pages;
}
```
