# Build Report — Task 2 (parse.ts) + Task 3 (corpus.ts)

**Date:** 2026-06-22  
**Branch:** feat/mcp-server  
**Status:** DONE

---

## What was built

### Task 2 — `server/src/mail/parse.ts`

Three exported functions:

| Export | Signature | Notes |
|--------|-----------|-------|
| `parseWMeta` | `(html: string) => Record<string, string>` | Extracts the 8 WMETA keys from the `<!--WMETA … -->` comment block. Returns empty-string defaults for missing keys. |
| `extractText` | `(html: string) => string` | Strips WMETA comment, `wmsg-header` div (with nested-div depth tracking), `<style>` / `<script>` blocks, all HTML tags, `data:` URIs, decodes 6 basic HTML entities, collapses whitespace. |
| `messageStem` | `(filename: string) => string` | Produces `YYYY-MM-DD_HHMM_<id12>` from a full filename (strips directory prefix, `.html` extension, and the subject segment). Uses `slice(0,15)` + `slice(-12)`. |

### Task 3 — `server/src/mail/corpus.ts`

Six exported functions:

| Export | Signature | Notes |
|--------|-----------|-------|
| `listMessages` | `() => MessageEntry[]` | Reads `mailDir` via `readdirSync`; excludes `_`-prefixed files and non-`.html` files. Uses a lazy cached `Index` struct. |
| `readMessage` | `(idOrStem: string) => Message \| null` | Resolves by stem, `.html` filename, or full EntryID (entryid map is built lazily on first ID lookup). Path-traversal inputs (`..`, absolute paths) return `null`. |
| `entryIdOf` | `(idOrStem: string) => string \| null` | Thin wrapper over `readMessage`; returns `meta.entryid` or null. |
| `attachmentsOf` | `(stem: string) => AttachmentEntry[]` | Reads `<mailDir>/_attachments/<stem>/`; returns `[]` for missing directory or traversal attempts. |
| `readIndexTsv` | `() => IndexRow[]` | Parses `_index.tsv` (tab-separated, header row); returns typed row objects. |
| `lastSync` | `() => string` | Returns trimmed contents of `_last-sync.txt`. |

`invalidateCache()` is also exported for use by `sync_now` (Task 10).

---

## Test results

```
node --import tsx --test test/parse.test.ts test/corpus.test.ts

tests 57  |  pass 57  |  fail 0  |  skip 0
suites 9   |  duration ~4.7 s
```

- **parse.test.ts** — 29 tests across 3 suites (parseWMeta × 11, extractText × 11, messageStem × 7). All pure unit tests with inline fixtures.
- **corpus.test.ts** — 28 tests across 6 suites. Integration tests gated on `corpusExists`; ran against the real `Mail/` folder (3,200+ `.html` files). "Returns null for unknown stem" tests include entryid map warmup over the full corpus (~3 s cold).

---

## Design decisions & constraints observed

- **No SQLite** — corpus.ts is filesystem-only (plan note: SQLite layer is Task 5). The lazy index map approach keeps this task independent.
- **`mailDir` confinement** — all file reads go through `assertInsideMailDir()` which checks `path.relative()` for `..` prefix.
- **EntryID map is lazily populated** — reading all 3,200 `.html` files just to build the entryid→file map would be slow. The map is only constructed on the first call that needs entryid resolution. Subsequent calls reuse it.
- **`invalidateCache()`** — exported for `sync_now` to call after a VBScript sync so the next `listMessages` picks up new files.
- **`messageStem` accuracy** — the implementation matches the plan spec exactly (`slice(0,15)` = `YYYY-MM-DD_HHMM`, `slice(-12)` = last 12 hex chars before ext). Verified against real filenames in the corpus.

---

## Files created

- `server/src/mail/parse.ts`
- `server/src/mail/corpus.ts`
- `server/test/parse.test.ts`
- `server/test/corpus.test.ts`
- `.superpowers/sdd/build-A-report.md` (this file)
