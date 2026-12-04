# `nostics` and `docs-check` Findings

## `vercel-labs/nostics` (researched 2026-12-04)
- Published on npm as `nostics`: zero-dependency TypeScript-native runtime library (`defineDiagnostics({ docsBase, reporters, codes })`, `Diagnostic` class extending `Error`, `diagnostics.CODE.is(error)` type-guard).
- Does **not** auto-generate markdown pages; instead attaches `docsBase` URLs (e.g., `docsBase: (code) => ...`) and structured `why` / `fix` metadata to emitted diagnostics.

## `scripts/docs-check.ts` (`t128n/msoutlook-mcp@6c8d5aa`)
- `npm run docs:check` runs `tsx scripts/docs-check.ts`.
- `walkDocs()` recursively scans `.md` files under `docs/` (excluding `docs/release-notes/` and `docs/release.md` — note: `docs/agents/` is not yet excluded).
- Enforces 5 checks:
  1. `checkExamples`: fenced code blocks require a language tag; `NON_CODE_LANGS` allows `bash`, `sh`, `shell`, `text`, `output`, `console`, `pseudocode`; `json` is parsed; `ts`/`typescript` are typechecked via `tsc`. (`mermaid` is not yet in `NON_CODE_LANGS`.)
  2. `checkCoverage`: 1:1 match between `### <name>` in `docs/reference/tools.md` / `configuration.md` and `getPublicSurface()`.
  3. `checkCrossLinks`: inline code matching `surface.all` must link to `reference/(tools|configuration).md#...`; guides and reference `###` entries must link to `../learn.md#<anchor>`.
  4. `checkLinks`: local `.md` links and `#anchor` headings must resolve on disk.
  5. `checkRedirects`: `docs/urls.json` and `docs/redirects.json` must stay in sync with all walked `.md` files and headings.
- Frontmatter (`---`) is not currently stripped by `extractAnchors` or `checkExamples`.
